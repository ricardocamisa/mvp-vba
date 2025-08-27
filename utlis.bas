Public Enum EntityState
    Added = 1
    Deleted = 2
    Modified = 3
    Unchanged = 4
End Enum

Sub Test_ProductModel()
    Dim model As New ProductModel
    
    model.Name = "Caderno"
    model.Description = "Caderno capa dura"
    model.Price = 1500
    model.Stock = 10
    model.State = EntityState.Added
    
    MsgBox model.SaveChanges
End Sub

