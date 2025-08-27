Option Explicit

Implements IGenericRepository
Private master As New MasterRepository
Private selectAll As String
Private selectById As String
Private insert As String
Private update As String
Private delete As String

Private Sub Class_Initialize()
    selectAll = "SELECT IdPk, Name, Description, Price, Stock FROM Products"
    insert = "INSERT INTO Products (Name, Description, Price, Stock) VALUES (?, ?, ?, ?)"
    update = "UPDATE Products SET Name=?, Description=?, Price=?, Stock=? WHERE IdPk=?"
    delete = "DELETE FROM Products WHERE IdPk=?"
    selectById = "SELECT IdPk, Name, Description, Price, Stock FROM Products WHERE IdPk=?"
End Sub

' GetAll
Public Function IGenericRepository_GetAll() As ADODB.Recordset
    Set IGenericRepository_GetAll = master.ExecuteReader(selectAll)
End Function

' GetById
Public Function GetById(Id As Integer) As ADODB.Recordset
    With master
        .AddParameter "@IdPk", Id
        Set GetById = .ExecuteReader(selectById)
    End With
End Function

' Add
Public Function IGenericRepository_Add(Entity As Variant) As Integer
    With master
        .AddParameter "@Name", Entity.Name
        .AddParameter "@Description", Entity.Description
        .AddParameter "@Price", Entity.Price
        .AddParameter "@Stock", Entity.Stock
        
        IGenericRepository_Add = .ExecuteNonQuery(insert)
    End With
End Function

' Edit
Public Function IGenericRepository_Edit(Entity As Variant) As Integer
    With master
        .AddParameter "@Name", Entity.Name
        .AddParameter "@Description", Entity.Description
        .AddParameter "@Price", Entity.Price
        .AddParameter "@Stock", Entity.Stock
        .AddParameter "@IdPk", Entity.IdPk
        
        IGenericRepository_Edit = .ExecuteNonQuery(update)
    End With
End Function

' Remove
Public Function IGenericRepository_Remove(Id As Integer) As Integer
    With master
        .AddParameter "@IdPk", Id
        IGenericRepository_Remove = .ExecuteNonQuery(delete)
    End With
End Function

