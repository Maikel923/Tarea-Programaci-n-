VERSION 5.00
Begin VB.Form frmDiaSemana 
   Caption         =   "Dia de la Semana "
   ClientHeight    =   3255
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5715
   BeginProperty Font 
      Name            =   "Calibri"
      Size            =   15.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   3255
   ScaleWidth      =   5715
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton dtnDia 
      Caption         =   "Determinar Dia "
      Height          =   975
      Left            =   1920
      TabIndex        =   2
      Top             =   1560
      Width           =   1935
   End
   Begin VB.TextBox txtDia 
      Height          =   525
      Left            =   2640
      TabIndex        =   1
      Top             =   480
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Ingresar Numero "
      Height          =   855
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   1815
   End
End
Attribute VB_Name = "frmDiaSemana"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub dtnDia_Click()
    Dim Dia As Integer
    
    Dia = txtDia
    
    Select Case Dia
    Case 1
        MsgBox "Lunes"
    Case 2
        MsgBox " Martes"
    Case 3
        MsgBox "Miercoles"
    Case 4
        MsgBox "Jueves"
    Case 5
        MsgBox "Viernes"
    Case 6
        MsgBox "Sabado"
    Case 7
        MsgBox "Domingo"
        
    
        
        
    End Select
    
    
     
    
End Sub
