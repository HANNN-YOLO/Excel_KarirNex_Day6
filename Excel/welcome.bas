Attribute VB_Name = "Module1"
Sub WelcomeToVBA()

    Dim Nama As String
    Dim Level As String
    Dim Kode As String
    Dim Pesan As String

    Nama = InputBox("Halo!" & vbCrLf & vbCrLf & _
                    "Siapa nama Anda?", _
                    "KarirNex VBA Challenge")

    If Nama = "" Then Exit Sub

    Level = InputBox("Level Excel Anda?" & vbCrLf & vbCrLf & _
                     "Pilihan:" & vbCrLf & _
                     "Beginner" & vbCrLf & _
                     "Intermediate" & vbCrLf & _
                     "Advanced", _
                     "KarirNex VBA Challenge")

    If Level = "" Then Exit Sub

    Kode = InputBox("Masukkan Kode Rahasia:" & vbCrLf & vbCrLf & _
                    "Hint: Nama penyelenggara bootcamp hari ini", _
                    "KarirNex VBA Challenge")

    If UCase(Kode) = "KARIRNEX" Then

        Pesan = "SELAMAT, " & Nama & "!" & vbCrLf & vbCrLf & _
                "Level Excel Anda : " & Level & vbCrLf & vbCrLf & _
                "[OK] Import File .BAS" & vbCrLf & _
                "[OK] Menjalankan VBA Macro" & vbCrLf & _
                "[OK] Menggunakan InputBox" & vbCrLf & _
                "[OK] Menggunakan MsgBox" & vbCrLf & vbCrLf

        Select Case UCase(Level)

            Case "BEGINNER"
                Pesan = Pesan & _
                        "Pesan untuk Anda:" & vbCrLf & _
                        "Jangan takut belajar Excel." & vbCrLf & _
                        "Semua expert pernah menjadi beginner."

            Case "INTERMEDIATE"
                Pesan = Pesan & _
                        "Pesan untuk Anda:" & vbCrLf & _
                        "Anda sudah berada di jalur yang tepat." & vbCrLf & _
                        "Saatnya naik level dengan VBA!"

            Case "ADVANCED"
                Pesan = Pesan & _
                        "Pesan untuk Anda:" & vbCrLf & _
                        "Skill Excel Anda sudah kuat." & vbCrLf & _
                        "Sekarang saatnya mengotomatisasi pekerjaan dengan VBA."

            Case Else
                Pesan = Pesan & _
                        "Terus belajar dan eksplorasi Excel setiap hari."

        End Select

        Pesan = Pesan & vbCrLf & vbCrLf & _
                "Welcome to VBA World!" & vbCrLf & vbCrLf & _
                "Excel Expert is not born, but trained."

        MsgBox Pesan, vbInformation, "Success"

    Else

        MsgBox "KODE SALAH!" & vbCrLf & vbCrLf & _
               "Hint: Nama penyelenggara bootcamp hari ini." & vbCrLf & _
               "Coba lagi ya.", _
               vbExclamation, "Try Again"

    End If

End Sub

