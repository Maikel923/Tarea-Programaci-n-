VERSION 5.00
Begin VB.Form frmPromedioPonderado 
   Caption         =   "Promedio Ponderado "
   ClientHeight    =   11085
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8115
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
   ScaleHeight     =   11085
   ScaleWidth      =   8115
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtNombre 
      Height          =   975
      Left            =   5040
      TabIndex        =   9
      Top             =   960
      Width           =   1095
   End
   Begin VB.TextBox txtCurso 
      Height          =   975
      Left            =   5040
      TabIndex        =   8
      Top             =   2520
      Width           =   1095
   End
   Begin VB.TextBox txtNota3 
      Height          =   1095
      Left            =   5040
      TabIndex        =   6
      Top             =   6960
      Width           =   1455
   End
   Begin VB.TextBox txtNota2 
      Height          =   1095
      Left            =   4920
      TabIndex        =   5
      Top             =   5520
      Width           =   1335
   End
   Begin VB.TextBox txtNota1 
      Height          =   975
      Left            =   4920
      TabIndex        =   2
      Top             =   4080
      Width           =   1335
   End
   Begin VB.CommandButton btnDeterminar 
      Caption         =   "Calcular Promedio "
      Height          =   1215
      Left            =   3120
      TabIndex        =   1
      Top             =   8880
      Width           =   2775
   End
   Begin VB.Label Label5 
      Caption         =   "Nombre de Curso"
      Height          =   735
      Left            =   1800
      TabIndex        =   10
      Top             =   2520
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "Nombre de Estudiante"
      Height          =   855
      Left            =   1560
      TabIndex        =   7
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label Label3 
      Caption         =   "Ingresar Nota3"
      Height          =   975
      Left            =   1680
      TabIndex        =   4
      Top             =   6960
      Width           =   2055
   End
   Begin VB.Label Label2 
      Caption         =   " Ingresar Nota2 "
      Height          =   855
      Left            =   1680
      TabIndex        =   3
      Top             =   5520
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Ingresar Nota1"
      Height          =   735
      Left            =   1800
      TabIndex        =   0
      Top             =   4080
      Width           =   1935
   End
End
Attribute VB_Name = "frmPromedioPonderado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Nota1 As Double
Dim Nota2 As Double
Dim Nota3 As Double
Dim Promedio As Double
Dim Nombre As String
Dim Curso As String

Private Sub btnDeterminar_Click()
    
   Nota1 = txtNota1
   Nota2 = txtNota2
   Nota3 = txtNota3
   Promedio = (Nota1 * 0.3) + (Nota2 * 0.3) + (Nota3 * 0.4)
   Nombre = txtNombre.Text
   Curso = txtCurso.Text
   
    Select Case Promedio
    
    Case Is = 100
    
    MsgBox "Nombre:" & Nombre & "curso:" & Curso & "Estudiante Exelente" & Promedio
    
    
    Case Is >= 70
    
    MsgBox "Nombre:" & Nombre & "curso:" & Curso & "Aprobado" & Promedio
    
    
    Case Is >= 60
    
    MsgBox "Nombre:" & Nombre & "curso:" & Curso & "Aplazado" & Promedio
    
    Case Else
    MsgBox "Nombre:" & Nombre & "curso:" & Curso & "Reprobado"
    
    
    End Select
    
      
End Sub

