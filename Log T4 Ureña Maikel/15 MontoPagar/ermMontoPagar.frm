VERSION 5.00
Begin VB.Form ermMontoPagar 
   Caption         =   "Monto a Pagar "
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   BeginProperty Font 
      Name            =   "Algerian"
      Size            =   15.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   3015
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnMontoPagar 
      Caption         =   "Monto a Pagar "
      Height          =   735
      Left            =   1680
      TabIndex        =   2
      Top             =   1800
      Width           =   1575
   End
   Begin VB.TextBox txtOpcion 
      Height          =   735
      Left            =   2880
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Ingresar opcion "
      Height          =   855
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   1815
   End
End
Attribute VB_Name = "ermMontoPagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim opcion As String
Dim total As Integer
Private Sub btnMontoPagar_Click()
    
    opcion = txtOpcion.Text
    
    Select Case opcion
    
    Case "Plato del dia"
        total = 1800
    
    Case "Plato base"
        total = 1000
    
    Case "ensalada"
        total = 300
        
    Case "pollo"
        total = 500
        
    Case "res"
        total = 600
        
    Case "cerdo"
        total = 700
        
    Case "pescado"
        total = 800
        
    Case "refresco"
        total = 150
        
    End Select
    
    MsgBox "total a pagar:" & total

End Sub
