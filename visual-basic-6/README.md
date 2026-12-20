# Visual Basic 6.0 — All 29 Programs (`.frm` Source Code & Fixes)

> **Lab manual:** [`visual-basic-programs.docx`](visual-basic-programs.docx) · **Docs:** [`vb-documentation.docx`](vb-documentation.docx)
> **VB6 Project & Forms:** [`project/Project1.vbp`](project/Project1.vbp) + **29 `.frm` files** in [`project/`](project/)

> **Note on VB6 IDE installer:** Proprietary Microsoft Visual Basic 6.0 (1998) setup binaries are not included in this public repository due to copyright/ToS. Open `project/Project1.vbp` on college lab PCs with VB6, or inspect/adapt the code below using free alternatives (Visual Studio Community / VB.NET or twinBASIC).

---

## Bugs & Typos Spotted (Word Manual vs Real `.frm` Files)

| Program | Issue Found | Fix |
| :--- | :--- | :--- |
| `formadd.frm` | In **`visual-basic-programs.docx` only**, `cmddiv_Click` wrote `a + b` and `cmdadd` was typoed as `cmsadd_Click`. **The actual `.frm` file is correct (`a / b` and `cmdadd_Click`).** | Use `formadd.frm` directly |
| `formlabel.frm` | Button click event is named `cmsmsg_Click()` instead of `cmdmsg_Click()` | Rename button `(Name)` to `cmdmsg` and event to `cmdmsg_Click` |
| `checkboxradio.frm` | **`Check2_Click()` and `Check3_Click()` both check `Check1.Value` instead of `Check2.Value` / `Check3.Value`!** | Check `Check2.Value = 1` in `Check2_Click` and `Check3.Value = 1` in `Check3_Click` |
| `greaterzero.frm` | Input `0` displays nothing | Add `Else: MsgBox "Number is zero"` |
| `greatesttwo.frm` | Equal numbers (`a = b`) print `b is greater than a` | Add `ElseIf b > a` and `Else` for equal |
| `greatestthree.frm` | Ties (e.g., `5, 5, 2`) print nothing | Use `>=` or handle ties |
| `dountil.frm` | Manual title says `20 - 35`, code loops `Do Until i > 45` (`20..45`) | Change condition to `Do Until i > 35` if `20..35` is required |

---

## Complete Index & Source Code (Form1 – Form29)

| Form | File | Category | Task |
| :---: | :--- | :--- | :--- |

| Form1 | [`formmessage.frm`](project/formmessage.frm) | Simple | Display welcome message in `MsgBox` |
| Form2 | [`formlabel.frm`](project/formlabel.frm) | Simple | Display welcome message in `Label` |
| Form3 | [`formadd.frm`](project/formadd.frm) | Simple | Calculator: Add, Subtract, Multiply, Divide |
| Form4 | [`formswap.frm`](project/formswap.frm) | Simple | Swap two numbers using temp variable |
| Form5 | [`formavg.frm`](project/formavg.frm) | Simple | Sum & Average of three numbers |
| Form6 | [`msgbox.frm`](project/msgbox.frm) | Simple | Display different `MsgBox` styles |
| Form7 | [`username.frm`](project/username.frm) | Simple | Greet user by name (`Hello <name>`) |
| Form8 | [`si.frm`](project/si.frm) | Simple | Simple Interest `(P * N * R) / 100` |
| Form9 | [`coloroptbutton.frm`](project/coloroptbutton.frm) | Controls | Change Form BackColor using Option buttons |
| Form10 | [`checkboxradio.frm`](project/checkboxradio.frm) | Controls | Font color (`OptionButton`) & style (`CheckBox`) |
| Form11 | [`greatesttwo.frm`](project/greatesttwo.frm) | Conditional | Greatest among two numbers |
| Form12 | [`oddeven.frm`](project/oddeven.frm) | Conditional | Check Odd or Even (`Mod 2`) |
| Form13 | [`greatestthree.frm`](project/greatestthree.frm) | Conditional | Greatest among three numbers |
| Form14 | [`greaterzero.frm`](project/greaterzero.frm) | Conditional | Check Positive or Negative |
| Form15 | [`DA.frm`](project/DA.frm) | Conditional | Calculate DA (90% ≤ 15000, else 105%) |
| Form16 | [`equalno.frm`](project/equalno.frm) | Conditional | Check if two numbers are equal |
| Form17 | [`forloop.frm`](project/forloop.frm) | Loops | Print 1–10 using `For` loop |
| Form18 | [`whileloop.frm`](project/whileloop.frm) | Loops | Print 10–20 using `While...Wend` |
| Form19 | [`dowhile.frm`](project/dowhile.frm) | Loops | Print 20–35 using `Do While...Loop` |
| Form20 | [`dountil.frm`](project/dountil.frm) | Loops | Print 20–45 using `Do Until...Loop` |
| Form21 | [`evenfor.frm`](project/evenfor.frm) | Loops | Print even & odd numbers 1–20 |
| Form22 | [`squarenos.frm`](project/squarenos.frm) | Loops | Print squares of numbers 1–10 |
| Form23 | [`sumofnos.frm`](project/sumofnos.frm) | Loops | Sum of 1..N using `For` loop |
| Form24 | [`factorial.frm`](project/factorial.frm) | Loops | Factorial of N using `For` loop |
| Form25 | [`series3.frm`](project/series3.frm) | Loops | Sum of series `1 + 4 + 7 + ... + 28` |
| Form26 | [`series.frm`](project/series.frm) | Loops | Sum of series `2 + 4 + 6 + ... + 20` |
| Form27 | [`areatriangle.frm`](project/areatriangle.frm) | Simple | Area of triangle `(1/2 * b * h)` |
| Form28 | [`salescommision.frm`](project/salescommision.frm) | Conditional | Sales commission (2% ≤ 50000, else 3%) |
| Form29 | [`circumference.frm`](project/circumference.frm) | Simple | Circumference of circle `(2 * 3.14 * r)` |

---

## Extracted VB6 Code

### Form1 — [`formmessage.frm`](project/formmessage.frm) — Display welcome message in `MsgBox`

```vb
Private Sub cmdexit_Click()
End
End Sub

Private Sub cmdmsg_Click()
MsgBox ("Welcome to Visual Basic 6.0")
End Sub
```

### Form2 — [`formlabel.frm`](project/formlabel.frm) — Display welcome message in `Label`

```vb
Private Sub cmdexit_Click()
End
End Sub

Private Sub cmsmsg_Click()
lblmsg.Caption = "Welcome to Visual Basic 6.0"
End Sub
```

### Form3 — [`formadd.frm`](project/formadd.frm) — Calculator: Add, Subtract, Multiply, Divide

```vb
Private Sub cmdadd_Click()
Dim a, b As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
Text3.Text = a + b
End Sub

Private Sub cmddiv_Click()
Dim a, b As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
Text3.Text = a / b
End Sub

Private Sub cmdexit_Click()
End
End Sub

Private Sub cmdmul_Click()
Dim a, b As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
Text3.Text = a * b
End Sub

Private Sub cmdsub_Click()
Dim a, b As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
Text3.Text = a - b
End Sub
```

### Form4 — [`formswap.frm`](project/formswap.frm) — Swap two numbers using temp variable

```vb
Private Sub Command1_Click()
Dim a, b, t As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
t = a
a = b
b = t
Text3.Text = a
Text4.Text = b
End Sub

Private Sub Command2_Click()
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text1.SetFocus
End Sub

Private Sub Command3_Click()
 Unload Me
End Sub
```

### Form5 — [`formavg.frm`](project/formavg.frm) — Sum & Average of three numbers

```vb
Dim a, b, c As Integer
Dim sum, avg As Double

Private Sub Command1_Click()
a = Val(Text1.Text)
b = Val(Text2.Text)
c = Val(Text3.Text)
sum = a + b + c
Text4.Text = sum
End Sub

Private Sub Command2_Click()
a = Val(Text1.Text)
b = Val(Text2.Text)
c = Val(Text3.Text)
avg = (a + b + c) / 3
Text5.Text = avg
End Sub

Private Sub Command3_Click()
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = ""
Text1.SetFocus
End Sub

Private Sub Command4_Click()
End
End Sub
```

### Form6 — [`msgbox.frm`](project/msgbox.frm) — Display different `MsgBox` styles

```vb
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
```

### Form7 — [`username.frm`](project/username.frm) — Greet user by name (`Hello <name>`)

```vb
Private Sub Command1_Click()
Dim a As String
a = Text1.Text
MsgBox ("Hello " & Text1.Text)
MsgBox ("Hello " & a)
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form8 — [`si.frm`](project/si.frm) — Simple Interest `(P * N * R) / 100`

```vb
Private Sub Command1_Click()
Dim p, n, r, si As Double
p = Val(Text1.Text)
n = Val(Text2.Text)
r = Val(Text3.Text)
si = (p * n * r) / 100
Text4.Text = si
End Sub

Private Sub Command2_Click()
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text1.SetFocus
End Sub
Private Sub Command3_Click()
End
End Sub
```

### Form9 — [`coloroptbutton.frm`](project/coloroptbutton.frm) — Change Form BackColor using Option buttons

```vb
Private Sub Option1_Click()
Me.BackColor = vbRed
End Sub

Private Sub Option2_Click()
Me.BackColor = vbGreen
End Sub

Private Sub Option3_Click()
Me.BackColor = vbBlue
End Sub
```

### Form10 — [`checkboxradio.frm`](project/checkboxradio.frm) — Font color (`OptionButton`) & style (`CheckBox`)

```vb
Private Sub Check1_Click()
If Check1.Value = 1 Then
Text1.FontBold = True
Else
Text1.FontBold = False
End If
End Sub

Private Sub Check2_Click()
If Check1.Value = 1 Then
Text1.FontItalic = True
Else
Text1.FontItalic = False
End If
End Sub

Private Sub Check3_Click()
If Check1.Value = 1 Then
Text1.FontUnderline = True
Else
Text1.FontUnderline = False
End If
End Sub

Private Sub Command1_Click()
End
End Sub

Private Sub Option1_Click()
Text1.ForeColor = vbRed
End Sub

Private Sub Option2_Click()
Text1.ForeColor = vbYellow
End Sub

Private Sub Option3_Click()
Text1.ForeColor = vbGreen
End Sub
```

### Form11 — [`greatesttwo.frm`](project/greatesttwo.frm) — Greatest among two numbers

```vb
Private Sub Command1_Click()
Dim a, b As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
If a > b Then
MsgBox a & " is greater than " & b
Else
MsgBox b & " is greater than " & a
End If
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form12 — [`oddeven.frm`](project/oddeven.frm) — Check Odd or Even (`Mod 2`)

```vb
Private Sub Command1_Click()
Dim a As Integer
a = Val(Text1.Text)
If a Mod 2 = 0 Then
MsgBox "Number is even number"
Else
MsgBox "Number is odd number"
End If
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form13 — [`greatestthree.frm`](project/greatestthree.frm) — Greatest among three numbers

```vb
Private Sub Command1_Click()
Dim a, b, c As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
c = Val(Text3.Text)
If a > b And a > c Then
MsgBox a & " is greater"
ElseIf b > a And b > c Then
MsgBox b & " is greater"
ElseIf c > a And c > b Then
MsgBox c & " is greater"
End If
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form14 — [`greaterzero.frm`](project/greaterzero.frm) — Check Positive or Negative

```vb
Private Sub Command1_Click()
Dim a As Integer
a = Val(Text1.Text)
If a > 0 Then
MsgBox ("Number is positive number")
ElseIf a < 0 Then
MsgBox ("Number is negative number")
End If
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form15 — [`DA.frm`](project/DA.frm) — Calculate DA (90% ≤ 15000, else 105%)

```vb
Private Sub Command1_Click()
Dim bs, da As Double
bs = Val(Text1.Text)
If bs <= 15000 Then
da = bs * 90 / 100
Else
da = bs * 105 / 100
End If
MsgBox ("DA is " & da)
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form16 — [`equalno.frm`](project/equalno.frm) — Check if two numbers are equal

```vb
Private Sub Command1_Click()
Dim a, b As Integer
a = Val(Text1.Text)
b = Val(Text2.Text)
If a = b Then
MsgBox (" Both Numbers are equal")
Else
MsgBox (" Both Numbers are not equal")
End If
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form17 — [`forloop.frm`](project/forloop.frm) — Print 1–10 using `For` loop

```vb
Private Sub Command1_Click()
Dim i As Integer
For i = 1 To 10 Step 1
Print i
Next
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form18 — [`whileloop.frm`](project/whileloop.frm) — Print 10–20 using `While...Wend`

```vb
Private Sub Command1_Click()
Dim i As Integer
i = 10
While i <= 20
Print i
i = i + 1
Wend

End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form19 — [`dowhile.frm`](project/dowhile.frm) — Print 20–35 using `Do While...Loop`

```vb
Private Sub Command1_Click()
Dim i As Integer
i = 20
Do While i <= 35
Print i
i = i + 1
Loop
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form20 — [`dountil.frm`](project/dountil.frm) — Print 20–45 using `Do Until...Loop`

```vb
Private Sub Command1_Click()
Dim i As Integer
i = 20
Do Until i > 45
Print i
i = i + 1
Loop
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form21 — [`evenfor.frm`](project/evenfor.frm) — Print even & odd numbers 1–20

```vb
Private Sub Command1_Click()
Dim i As Integer
For i = 1 To 20
If i Mod 2 = 0 Then
Print i
End If
Next
End Sub

Private Sub Command2_Click()
Dim i As Integer
For i = 1 To 20
If Not i Mod 2 = 0 Then
Print i
End If
Next
End Sub
```

### Form22 — [`squarenos.frm`](project/squarenos.frm) — Print squares of numbers 1–10

```vb
Private Sub Command1_Click()
Dim i, sq As Integer
For i = 1 To 10
sq = i * i
Print i, sq
Next
End Sub
```

### Form23 — [`sumofnos.frm`](project/sumofnos.frm) — Sum of 1..N using `For` loop

```vb
Private Sub Command1_Click()
Dim n, i, sum As Integer
sum = 0
n = Val(Text1.Text)
For i = 1 To n
sum = sum + i
Next
MsgBox ("Sum of numbers are " & sum)
End Sub

Private Sub Command2_Click()
Text1.Text = ""
End Sub

Private Sub Command3_Click()
End
End Sub
```

### Form24 — [`factorial.frm`](project/factorial.frm) — Factorial of N using `For` loop

```vb
Private Sub Command1_Click()
Dim i, n, f As Integer
n = Val(Text1.Text)
f = 1
For i = 1 To n
f = f * i
Next
MsgBox ("Factorial of " & n & " is " & f)
End Sub

Private Sub Command2_Click()
Text1.Text = ""
Text1.SetFocus
End Sub

Private Sub Command3_Click()
End
End Sub
```

### Form25 — [`series3.frm`](project/series3.frm) — Sum of series `1 + 4 + 7 + ... + 28`

```vb
Private Sub Command1_Click()
Dim i, sum As Integer
sum = 0
For i = 1 To 28 Step 3
sum = sum + i
Next
MsgBox ("Sum of series is " & sum)
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form26 — [`series.frm`](project/series.frm) — Sum of series `2 + 4 + 6 + ... + 20`

```vb
Private Sub Command1_Click()
Dim i, sum As Integer
sum = 0
For i = 2 To 20 Step 2
sum = sum + i
Next
MsgBox ("Sum of series is " & sum)
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form27 — [`areatriangle.frm`](project/areatriangle.frm) — Area of triangle `(1/2 * b * h)`

```vb
Private Sub Command1_Click()
Dim b, h, area As Double
b = Val(Text1.Text)
h = Val(Text2.Text)
area = 1 / 2 * b * h
MsgBox ("Area of Triangle is " & area)
End Sub

Private Sub Command2_Click()
Unload Me
End Sub
```

### Form28 — [`salescommision.frm`](project/salescommision.frm) — Sales commission (2% ≤ 50000, else 3%)

```vb
Private Sub Command1_Click()
Dim s, c As Double
s = Val(Text1.Text)
If s <= 50000 Then
c = s * 2 / 100
Else
c = s * 3 / 100
End If
MsgBox (" Commision is " & c)
End Sub

Private Sub Command2_Click()
End
End Sub
```

### Form29 — [`circumference.frm`](project/circumference.frm) — Circumference of circle `(2 * 3.14 * r)`

```vb
Private Sub Command1_Click()
Dim r, c As Double
r = Val(Text1.Text)
c = 2 * 3.14 * r
MsgBox ("Circumference is " & c)
End Sub

Private Sub Command2_Click()
End
End Sub
```
