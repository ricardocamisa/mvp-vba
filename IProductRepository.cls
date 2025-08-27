Option Explicit

Implements IGenericRepository

Public Function IGenericRepository_GetAll() As ADODB.Recordset
End Function

Public Function GetById(Id As Integer) As ADODB.Recordset
End Function

Public Function IGenericRepository_Add(Entity As Variant) As Integer
End Function

Public Function IGenericRepository_Edit(Entity As Variant) As Integer
End Function

Public Function IGenericRepository_Remove(Id As Integer) As Integer
End Function




