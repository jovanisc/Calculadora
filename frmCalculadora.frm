VERSION 5.00
Begin VB.Form frmCalculadora 
   Caption         =   "Calculadora"
   ClientHeight    =   3615
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   3375
   ForeColor       =   &H8000000F&
   LinkTopic       =   "Form1"
   ScaleHeight     =   3615
   ScaleWidth      =   3375
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtPrimero 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   405
      Left            =   120
      TabIndex        =   22
      Top             =   120
      Width           =   2535
   End
   Begin VB.TextBox txtOperacion 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   495
      Left            =   2760
      TabIndex        =   21
      Top             =   480
      Width           =   495
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   615
      Left            =   2640
      TabIndex        =   20
      Top             =   2880
      Width           =   615
   End
   Begin VB.CommandButton cmdRaiz 
      Caption         =   "\/¯¯"
      Height          =   615
      Left            =   2640
      TabIndex        =   19
      Top             =   2280
      Width           =   615
   End
   Begin VB.CommandButton cmdCe 
      Caption         =   "CE"
      Height          =   615
      Left            =   2640
      TabIndex        =   18
      Top             =   1680
      Width           =   615
   End
   Begin VB.CommandButton cmdC 
      Caption         =   "C"
      Height          =   615
      Left            =   2640
      TabIndex        =   17
      Top             =   1080
      Width           =   615
   End
   Begin VB.CommandButton cmdSuma 
      Caption         =   "+"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2040
      TabIndex        =   16
      Top             =   2880
      Width           =   615
   End
   Begin VB.CommandButton cmdResta 
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2040
      TabIndex        =   15
      Top             =   2280
      Width           =   615
   End
   Begin VB.CommandButton cmdMult 
      Caption         =   "*"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2040
      TabIndex        =   14
      Top             =   1680
      Width           =   615
   End
   Begin VB.CommandButton cmdDiv 
      Caption         =   "/"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2040
      TabIndex        =   13
      Top             =   1080
      Width           =   615
   End
   Begin VB.CommandButton cmdIgual 
      Caption         =   "="
      Height          =   615
      Left            =   1320
      TabIndex        =   12
      Top             =   2880
      Width           =   615
   End
   Begin VB.CommandButton cmdPunto 
      Caption         =   "."
      Height          =   615
      Left            =   720
      TabIndex        =   11
      Top             =   2880
      Width           =   615
   End
   Begin VB.CommandButton cmd0 
      Caption         =   "0"
      Height          =   615
      Left            =   120
      TabIndex        =   10
      Top             =   2880
      Width           =   615
   End
   Begin VB.CommandButton cmd3 
      Caption         =   "3"
      Height          =   615
      Left            =   1320
      TabIndex        =   9
      Top             =   2280
      Width           =   615
   End
   Begin VB.CommandButton cmd2 
      Caption         =   "2"
      Height          =   615
      Left            =   720
      TabIndex        =   8
      Top             =   2280
      Width           =   615
   End
   Begin VB.CommandButton cmd1 
      Caption         =   "1"
      Height          =   615
      Left            =   120
      TabIndex        =   7
      Top             =   2280
      Width           =   615
   End
   Begin VB.CommandButton cmd6 
      Caption         =   "6"
      Height          =   615
      Left            =   1320
      TabIndex        =   6
      Top             =   1680
      Width           =   615
   End
   Begin VB.CommandButton cmd5 
      Caption         =   "5"
      Height          =   615
      Left            =   720
      TabIndex        =   5
      Top             =   1680
      Width           =   615
   End
   Begin VB.CommandButton cmd4 
      Caption         =   "4"
      Height          =   615
      Left            =   120
      TabIndex        =   4
      Top             =   1680
      Width           =   615
   End
   Begin VB.CommandButton cmd9 
      Caption         =   "9"
      Height          =   615
      Left            =   1320
      TabIndex        =   3
      Top             =   1080
      Width           =   615
   End
   Begin VB.CommandButton cmd8 
      Caption         =   "8"
      Height          =   615
      Left            =   720
      TabIndex        =   2
      Top             =   1080
      Width           =   615
   End
   Begin VB.CommandButton cmd7 
      Caption         =   "7"
      Height          =   615
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   615
   End
   Begin VB.TextBox txtCalculos 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   2535
   End
End
Attribute VB_Name = "frmCalculadora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmd0_Click()
txtCalculos = "0"
End Sub

Private Sub cmd1_Click()
txtCalculos = "1"
End Sub

Private Sub cmd2_Click()
txtCalculos = "2"
End Sub

Private Sub cmd3_Click()
txtCalculos = "3"
End Sub

Private Sub cmd4_Click()
txtCalculos = "4"
End Sub

Private Sub cmd5_Click()
txtCalculos = "5"
End Sub

Private Sub cmd6_Click()
txtCalculos = "6"
End Sub

Private Sub cmd7_Click()
txtCalculos = "7"
End Sub

Private Sub cmd8_Click()
txtCalculos = "8"
End Sub

Private Sub cmd9_Click()
txtCalculos = "9"
End Sub

Private Sub cmdC_Click()
txtPrimero = " "
txtSegundo = " "
txtCalculos = " "
txtOperacion = " "
txtCalculos.SetFocus
End Sub

Private Sub cmdCe_Click()
txtCalculos.Text = " "
txtCalculos.SetFocus
End Sub

Private Sub cmdDiv_Click()
txtPrimero.Text = Val(txtCalculos.Text)
txtOperacion = "/"
txtCalculos.Text = " "
txtCalculos.SetFocus
End Sub

Private Sub cmdIgual_Click()
If txtOperacion.Text = "+" Then
txtCalculos.Text = Val(txtPrimero.Text) + Val(txtCalculos.Text)
Else
If txtOperacion.Text = "-" Then
txtCalculos.Text = Val(txtPrimero.Text) - Val(txtCalculos.Text)
Else
If txtOperacion.Text = "*" Then
txtCalculos.Text = Val(txtPrimero.Text) * Val(txtCalculos.Text)
Else
If txtOperacion.Text = "/" Then
txtCalculos.Text = Val(txtPrimero.Text) / Val(txtCalculos.Text)
Else
txtCalculos.Text = "ERROR"
End If
End If
End If
End If
End Sub

Private Sub cmdMult_Click()
txtPrimero.Text = Val(txtCalculos.Text)
txtOperacion = "*"
txtCalculos.Text = " "
txtCalculos.SetFocus
End Sub

Private Sub cmdPunto_Click()
txtCalculos = "."
End Sub

Private Sub cmdRaiz_Click()
txtCalculos.Text = Val(txtCalculos.Text) ^ 0.5
txtCalculos.SetFocus
End Sub

Private Sub cmdResta_Click()
txtPrimero.Text = Val(txtCalculos.Text)
txtOperacion = "-"
txtCalculos.Text = " "
txtCalculos.SetFocus
End Sub

Private Sub cmdSalir_Click()
End
End Sub

Private Sub cmdSuma_Click()
txtPrimero.Text = Val(txtCalculos.Text)
txtOperacion = "+"
txtCalculos.Text = " "
txtCalculos.SetFocus
End Sub


Private Sub Form_Load()
txtCalculos.Text = "BIENVENIDO"
End Sub
