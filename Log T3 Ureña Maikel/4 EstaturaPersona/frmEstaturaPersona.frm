VERSION 5.00
Begin VB.Form frmEstaturaPersona 
   Caption         =   "Progama Estarura de una Persona "
   ClientHeight    =   3825
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5700
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   15.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   3825
   ScaleWidth      =   5700
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnDeterminar 
      Caption         =   "Determinar Estatura "
      Height          =   735
      Left            =   1680
      TabIndex        =   2
      Top             =   2400
      Width           =   2775
   End
   Begin VB.TextBox txtEstatura 
      Height          =   615
      Left            =   2880
      TabIndex        =   1
      Top             =   480
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Ingrese Estatura "
      Height          =   855
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   1935
   End
End
Attribute VB_Name = "frmEstaturaPersona"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnDeterminar_Click()
    Dim Estatura As Integer

    Estatura = Val(txtEstatura.Text)
    
    Select Case Estatura
        Case Is <= 150
        MsgBox " Persona de estatura baja"
        Case 151 To 170
        MsgBox "Persona de estatura media "
        Case Is >= 171
        MsgBox "Persona de estatura alta "
        
        
       
        
        End Select
    
    
        End Sub
        
        
        

 

 
 


