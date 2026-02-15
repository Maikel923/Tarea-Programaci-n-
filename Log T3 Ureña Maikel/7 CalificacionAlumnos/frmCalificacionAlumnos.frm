VERSION 5.00
Begin VB.Form frmCalificacionAlumnos 
   Caption         =   "Calificacion de Alumnos "
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   BeginProperty Font 
      Name            =   "Arial Narrow"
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
   Begin VB.CommandButton btnDeterminar 
      Caption         =   "Determinar Nota"
      Height          =   735
      Left            =   1440
      TabIndex        =   2
      Top             =   1920
      Width           =   1815
   End
   Begin VB.TextBox txtnota 
      Height          =   525
      Left            =   2520
      TabIndex        =   1
      Top             =   480
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Ingresar  Letra "
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "frmCalificacionAlumnos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnDeterminar_Click()
Dim Nota As Integer


    Nota = Val(txtnota.Text)
    
    Select Case Nota
    Case Is >= 9
        MsgBox "A"
    Case Is >= 8
        MsgBox "B"
    Case Is >= 7
        MsgBox "C"
    Case Is >= 6
        MsgBox "D"
        Case Else
        MsgBox "F"
        
        
    End Select
        
End Sub
