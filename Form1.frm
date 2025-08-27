VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Form1 
   Caption         =   "PADRÃO DE SOFTWARE MVP EM VBA - CRUD COMPLETO"
   ClientHeight    =   6975
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12270
   OleObjectBlob   =   "Form1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private ProductModel As New ProductModel
Private currentId As Integer  ' Guarda o Id do produto sendo editado


Private Sub btnNew_Click()
    ' Limpa os campos para inserir um novo produto
    ClearForm
    
    ' Estado do modelo como "novo"
    ProductModel.State = EntityState.Added
End Sub

Private Sub btnCancel_Click()
    ' Cancela a operação e limpa campos
    ClearForm
    
    ProductModel.State = EntityState.Unchanged
End Sub

Private Sub btnEdit_Click()
    ' Preenche os campos com os dados da linha selecionada da lista
    Dim row As Long
    row = Me.DataGridView.ListIndex
    
    If row = -1 Then
        MsgBox "Selecione um produto na lista para editar.", vbExclamation
        Exit Sub
    End If
    
    currentId = Me.DataGridView.List(row, 0)
    Me.txtName.value = Me.DataGridView.List(row, 1)
    Me.txtDescription.value = Me.DataGridView.List(row, 2)
    Me.txtPrice.value = Me.DataGridView.List(row, 3)
    Me.txtStock.value = Me.DataGridView.List(row, 4)
    
    ' Marca o estado para edição
    ProductModel.State = EntityState.Modified
End Sub

Private Sub btnDelete_Click()
    Dim row As Long
    
    row = Me.DataGridView.ListIndex
    If row = -1 Then
        MsgBox "Selecione um produto para remover.", vbExclamation
        Exit Sub
    End If
    
    currentId = CInt(Me.DataGridView.List(row, 0))
    
    If MsgBox("Deseja realmente excluir este produto?", vbYesNo + vbQuestion) = vbYes Then
        ProductModel.State = EntityState.Deleted
        ProductModel.IdPk = currentId
        MsgBox ProductModel.Remove(currentId), vbInformation
        ListProducts
    End If
End Sub

Private Sub btnSave_Click()
    Dim product As New ProductEntity
    
    ' Validação básica
    If Trim(Me.txtName.Text) = "" Then
        MsgBox "Informe o nome do produto.", vbExclamation
        Exit Sub
    End If
    
    ' Monta entidade
    product.IdPk = IIf(IsNull(currentId), 0, currentId)
    product.Name = Me.txtName.Text
    product.Description = Me.txtDescription.Text
    product.Price = val(Me.txtPrice.Text)
    product.Stock = val(Me.txtStock.Text)
    
    ' Decide se é Add ou Edit
    If IsNull(currentId) Or currentId = 0 Then
        ProductModel.Add product
    Else
        ProductModel.Edit product
    End If
    
    ' Atualiza lista e limpa form
    ListProducts
    ClearForm
End Sub

' -------------------------------
' Lista os produtos
' -------------------------------
Sub ListProducts()
    Dim rs As ADODB.Recordset
    Dim dataArr() As Variant
    Dim i As Long
    
    Set rs = ProductModel.GetAll()
    
    Me.DataGridView.Clear
    
    If Not rs.EOF Then
        dataArr = rs.GetRows()
        For i = LBound(dataArr, 2) To UBound(dataArr, 2)
            Me.DataGridView.AddItem
            Me.DataGridView.List(i, 0) = dataArr(0, i) ' IdPk
            Me.DataGridView.List(i, 1) = dataArr(1, i) ' Name
            Me.DataGridView.List(i, 2) = dataArr(2, i) ' Description
            Me.DataGridView.List(i, 3) = dataArr(3, i) ' Price
            Me.DataGridView.List(i, 4) = dataArr(4, i) ' Stock
        Next i
    End If
    
    rs.Close
    Set rs = Nothing
End Sub

Sub ListProductById(Id As Integer)
    Dim rs As ADODB.Recordset
    Dim dataArr() As Variant
    Dim i As Long
    
    Set rs = ProductModel.GetById(Id)
    
    Me.DataGridView.Clear
    
    If Not rs.EOF Then
        dataArr = rs.GetRows()
        For i = LBound(dataArr, 2) To UBound(dataArr, 2)
            Me.DataGridView.AddItem
            Me.DataGridView.List(i, 0) = dataArr(0, i) ' IdPk
            Me.DataGridView.List(i, 1) = dataArr(1, i) ' Name
            Me.DataGridView.List(i, 2) = dataArr(2, i) ' Description
            Me.DataGridView.List(i, 3) = dataArr(3, i) ' Price
            Me.DataGridView.List(i, 4) = dataArr(4, i) ' Stock
        Next i
    End If
    
    rs.Close
    Set rs = Nothing
End Sub

' -------------------------------
' Limpa os campos do formulário
' -------------------------------
Private Sub ClearForm()
    Me.txtName.Text = ""
    Me.txtDescription.Text = ""
    Me.txtPrice.Text = ""
    Me.txtStock.Text = ""
    currentId = 0
    Me.txtName.SetFocus
End Sub

Private Sub txtSearch_Change()
    If txtSearch.value <> "" And IsNumeric(txtSearch.value) Then
        Call ListProductById(CInt(Trim(txtSearch.value)))
    Else
        Call ListProducts
    End If
End Sub

' -------------------------------
' Inicialização do formulário
' -------------------------------
Private Sub UserForm_Initialize()
    ' Configuro o ListBox (DataGridView fake)
    With Me.DataGridView
        .ColumnCount = 5   ' Id, Name, Description, Price, Stock
        .ColumnHeads = False
        .ColumnWidths = "40;80;110;80;60"
    End With
    
    ' Carrega os produtos
    ListProducts
End Sub
