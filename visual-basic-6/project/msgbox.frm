VERSION 5.00
Begin VB.Form Form6 
   Caption         =   "Form6"
   ClientHeight    =   7365
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13560
   LinkTopic       =   "Form6"
   ScaleHeight     =   7365
   ScaleWidth      =   13560
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command6 
      Caption         =   "Exit"
      Height          =   495
      Left            =   7920
      TabIndex        =   5
      Top             =   4800
      Width           =   1815
   End
   Begin VB.CommandButton Command5 
      Caption         =   "VB Ok"
      Height          =   615
      Left            =   2640
      TabIndex        =   4
      Top             =   3600
      Width           =   1695
   End
   Begin VB.CommandButton Command4 
      Caption         =   "VB Information"
      Height          =   615
      Left            =   5160
      TabIndex        =   3
      Top             =   4800
      Width           =   1815
   End
   Begin VB.CommandButton Command3 
      Caption         =   "VB Exclaimation"
      Height          =   615
      Left            =   2400
      TabIndex        =   2
      Top             =   4800
      Width           =   1695
   End
   Begin VB.CommandButton Command2 
      Caption         =   "VB Critical"
      Height          =   615
      Left            =   8160
      TabIndex        =   1
      Top             =   3600
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK Cancel"
      Height          =   615
      Left            =   5160
      TabIndex        =   0
      Top             =   3600
      Width           =   1935
   End
End
Attribute VB_Name = "Form6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
MsgBox "Hello World !!", vbOKCancel
End Sub

Private Sub Command2_Click()
MsgBox "Hello World !!", vbCritical
End Sub

Private Sub Command3_Click()
MsgBox "Hello World !!", vbExclamation
End Sub

Private Sub Command4_Click()
MsgBox "Hello World !!", vbInformation, "My Project"
End Sub

Private Sub Command5_Click()
MsgBox "Hello World"
End Sub

Private Sub Command6_Click()
Unload Me
'end
End Sub
