Welcome to the Yr10-IT wiki!

So the Ipood
Basic Add Music n Time  - Is the below the best way?

Sub Addmusic_Click()
Dim Music, Time As Integer
Dim MySong As Variant

MySong = Array("Will DeLaRu", "Sam Z", "MattHarizon", "A_Xu", "InSinA", "BoyGoat", "BloodyJonno", "TheRohan", "AnthonyRap", "Murder to excellence", "Michael Rulz", "Alx D Lopez", "KidCooper", "King Ryan", "LoveThatJeffrey")
For Music = 2 To 9

Range("B" & Music).Select
    If ActiveCell.Text = "" Then
    ActiveCell = MySong(Round(Rnd() * 14))
    Time = Round(Rnd() * 5) + 1
    Range("C" & Music).Select
    ActiveCell = Time
    Exit For
    Music = 9
End If
Next
End Sub
