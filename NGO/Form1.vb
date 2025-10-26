Imports System.Data.OleDb
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Printing


Public Class Form1
    Dim appPath As String = Application.StartupPath()
    Public dbpath As String = appPath & "\Database.accdb"

    Dim mRow As Integer = 0
    Dim newpage As Boolean = True
    Dim idstatus As String
    Dim currentstat As String = ""
    Dim oconsearch As New OleDbConnection()


    Dim dbsource As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""


    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        ' unique new identification

        If RadioButton1.Checked = True Then
            currentstat = "Active"
        ElseIf RadioButton2.Checked = True Then
            currentstat = "Non-Active"
        End If

        If (org.Text = String.Empty OrElse offadd.Text = String.Empty OrElse objective.Text = String.Empty OrElse classi.Text = String.Empty OrElse cellnum.Text = String.Empty OrElse servopp.Text = String.Empty OrElse comserv.Text = String.Empty OrElse aff.Text = String.Empty OrElse nameapp.Text = String.Empty OrElse tbpos.Text = String.Empty OrElse membernum.Text = String.Empty OrElse prescontact.Text = String.Empty OrElse currentstat = "") Then
            MsgBox("Please fill-in all requested information")
        Else

            Dim result As Integer = MessageBox.Show("Are you want to add this?", "ADDDING", MessageBoxButtons.YesNo)

            If result = DialogResult.Yes Then

                Dim sdate As String = Date.Today
                Dim stime As String = TimeOfDay

                Dim c1date As String = sdate.Substring(sdate.Length - 2)

                Dim c2date As String = sdate.Substring(0, 1)
                Dim c3date As String = sdate.Substring(2, 2)

                Dim rn As New Random
                Dim n As String = rn.Next(1, 10000)


                Dim stimedate As String = c1date & "-" & c2date & c3date & "-" & n



                Try
                    Using conn As New OleDbConnection(dbsource)
                        conn.Open()
                        Dim querry As String = "INSERT INTO [Orga] ([Organization],[datereg],[Officeadd],[telephonenum],[celnum],[objective],[serviceopp],[comserv],[affiliations],[posti],[classification],[membernum],[presnum],[applicant],[status],[Identification]) VALUES (@organization,@datereg,@officeadd,@telephonenum,@celnum,@objective,@serviceopp,@comserv,@affiliations,@position,@classification,@membernum,@presnum,@applicant,@status,@iden)"
                        Using cmd As New OleDbCommand(querry, conn)
                            cmd.Parameters.AddWithValue("@organization", org.Text)
                            cmd.Parameters.AddWithValue("@datereg", datereg.Text)
                            cmd.Parameters.AddWithValue("@officeadd", offadd.Text)
                            cmd.Parameters.AddWithValue("@telephonenum", offnum.Text)
                            cmd.Parameters.AddWithValue("@celnum", cellnum.Text)
                            cmd.Parameters.AddWithValue("@objective", objective.Text)
                            cmd.Parameters.AddWithValue("@serviceopp", servopp.Text)
                            cmd.Parameters.AddWithValue("@comserv", comserv.Text)
                            cmd.Parameters.AddWithValue("@affiliations", aff.Text)
                            cmd.Parameters.AddWithValue("@position", tbpos.Text)
                            cmd.Parameters.AddWithValue("@classification", classi.Text)
                            cmd.Parameters.AddWithValue("@membernum", membernum.Text)
                            cmd.Parameters.AddWithValue("@presnum", prescontact.Text)
                            cmd.Parameters.AddWithValue("@applicant", nameapp.Text)
                            cmd.Parameters.AddWithValue("@status", currentstat)
                            cmd.Parameters.AddWithValue("@iden", stimedate)

                            cmd.ExecuteNonQuery()
                            MsgBox("Success!")
                            org.Text = ""
                            offadd.Text = ""
                            offnum.Text = ""
                            cellnum.Text = ""
                            datereg.Text = ""
                            objective.Text = ""
                            servopp.Text = ""
                            comserv.Text = ""
                            aff.Text = ""
                            nameapp.Text = ""
                            tbpos.Text = ""
                            membernum.Text = ""
                            prescontact.Text = ""
                            nameapp.Text = ""
                            stimedate = ""


                            RadioButton1.Checked = False
                            RadioButton2.Checked = False

                            Try
                                Dim con As New OleDbConnection
                                Dim ds As New DataSet
                                Dim dt As New DataTable
                                Dim da As New OleDbDataAdapter


                                con.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""
                                con.Open()
                                ds.Tables.Add(dt)

                                da = New OleDbDataAdapter("SELECT * FROM Orga", con)
                                da.Fill(dt)
                                da.Update(dt)
                                dgview.DataSource = dt.DefaultView

                                Dim da2 As New OleDbDataAdapter
                                Dim dt2 As New DataTable
                                da2 = New OleDbDataAdapter("SELECT Organization,datereg,Officeadd FROM Orga", con)
                                da2.Fill(dt2)
                                da2.Update(dt2)
                                dgvprint.DataSource = dt2.DefaultView

                                Dim recordCount As Integer = 0
                                For Each table As DataTable In ds.Tables
                                    recordCount += table.Rows.Count
                                    lbltotal.Text = recordCount.ToString()
                                Next

                                con.Close()
                            Catch ex As Exception
                                MsgBox("Error! - " & ex.Message)
                            End Try

                            conn.Close()
                        End Using
                    End Using
                Catch ex As Exception
                    MsgBox("Error! - " & ex.Message)
                End Try
            End If

        End If



    End Sub

    Private Sub offnum_KeyPress(sender As Object, e As KeyPressEventArgs) Handles offnum.KeyPress
        If Asc(e.KeyChar) <> 8 Then
            If Asc(e.KeyChar) < 48 Or Asc(e.KeyChar) > 57 Then
                e.Handled = True
            End If
        End If

    End Sub

    Private Sub cellnum_TextChanged(sender As Object, e As EventArgs) Handles cellnum.TextChanged

    End Sub

    Private Sub prescontact_TextChanged(sender As Object, e As EventArgs) Handles prescontact.TextChanged

    End Sub

    Private Sub cellnum_KeyPress(sender As Object, e As KeyPressEventArgs) Handles cellnum.KeyPress
        If Asc(e.KeyChar) <> 8 Then
            If Asc(e.KeyChar) < 48 Or Asc(e.KeyChar) > 57 Then
                e.Handled = True
            End If
        End If
    End Sub

    Private Sub Form1_KeyPress(sender As Object, e As KeyPressEventArgs) Handles MyBase.KeyPress
        If Asc(e.KeyChar) <> 8 Then
            If Asc(e.KeyChar) < 48 Or Asc(e.KeyChar) > 57 Then
                e.Handled = True
            End If
        End If
    End Sub

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        'MsgBox(dbpath.Substring(dbpath))
        'MsgBox(dbpath)


        Dim con As New OleDbConnection
        Dim ds As New DataSet
        Dim dt As New DataTable
        Dim da As New OleDbDataAdapter



        rborga.Checked = True

        If rbclass.Checked = True Then
            ComboBox1.Visible = True

        Else
            ComboBox1.Visible = False

        End If

        oconsearch.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""

        Button3.Enabled = False
        Try


            ' Dim con As New OleDbConnection
            ' Dim ds As New DataSet
            '  Dim dt As New DataTable
            '  Dim da As New OleDbDataAdapter
            '  Dim da2 As New OleDbDataAdapter
            '   Dim dt2 As New DataTable

            con.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""
            con.Open()
            ds.Tables.Add(dt)

            da = New OleDbDataAdapter("SELECT * FROM Orga", con)
            da.Fill(dt)
            dgview.DataSource = dt.DefaultView

            Dim da2 As New OleDbDataAdapter
            Dim dt2 As New DataTable
            da2 = New OleDbDataAdapter("SELECT Organization,datereg,Officeadd FROM Orga", con)
            da2.Fill(dt2)
            da2.Update(dt2)
            dgvprint.DataSource = dt2.DefaultView


            Dim recordCount As Integer = 0
            For Each table As DataTable In ds.Tables
                recordCount += table.Rows.Count
                lbltotal.Text = recordCount.ToString()
            Next


            con.Close()

        Catch ex As Exception

        End Try
    End Sub

    Private Sub Label7_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub Label19_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub dgview_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgview.CellClick
        Dim status1 As String
        Dim index As Integer

        ' get the index of the selected datagridview row
        index = e.RowIndex

        Dim selectedRow As DataGridViewRow
        selectedRow = dgview.Rows(index)

        ' now show data from the selected row to textboxes

        'org.Text = selectedRow.Cells(0).Value.ToString()

        org.Text = selectedRow.Cells(1).Value.ToString()
        offadd.Text = selectedRow.Cells(3).Value.ToString()
        offnum.Text = selectedRow.Cells(4).Value.ToString()
        cellnum.Text = selectedRow.Cells(5).Value.ToString()
        datereg.Text = selectedRow.Cells(2).Value.ToString()
        objective.Text = selectedRow.Cells(7).Value.ToString()
        servopp.Text = selectedRow.Cells(8).Value.ToString()
        comserv.Text = selectedRow.Cells(9).Value.ToString()
        aff.Text = selectedRow.Cells(10).Value.ToString()
        nameapp.Text = selectedRow.Cells(0).Value.ToString()
        tbpos.Text = selectedRow.Cells(12).Value.ToString()
        membernum.Text = selectedRow.Cells(14).Value.ToString()
        classi.Text = selectedRow.Cells(13).Value.ToString()
        prescontact.Text = selectedRow.Cells(17).Value.ToString()
        nameapp.Text = selectedRow.Cells(15).Value.ToString()
        '  lbl3.Text = selectedRow.Cells(0).Value.ToString()
        idstatus = selectedRow.Cells(0).Value.ToString()
        status1 = selectedRow.Cells(18).Value.ToString()

        If status1 = "Active" Then
            RadioButton1.Checked = True
            RadioButton2.Checked = False
        ElseIf status1 = "Non-Active" Then
            RadioButton1.Checked = False
            RadioButton2.Checked = True
        End If


        idfen.Text = idstatus

        Button1.Enabled = False
        Button3.Enabled = True
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click


        If RadioButton1.Checked = True Then
            currentstat = "Active"
        ElseIf RadioButton2.Checked = True Then
            currentstat = "Non-Active"
        End If

        Dim result As Integer = MessageBox.Show("UPDATE INFORMATION? Y/N", "Update?", MessageBoxButtons.YesNo)

        If result = DialogResult.Yes Then


            Try
                Using conn As New OleDbConnection(dbsource)
                    conn.Open()
                    Dim querry2 As String = "UPDATE Orga SET posti = '" & tbpos.Text & "', Organization = '" & org.Text & "', classification = '" & classi.Text & "', celnum = '" & cellnum.Text & "', objective = '" & objective.Text & "' , datereg = '" & datereg.Text & "' , Officeadd = '" & offadd.Text & "' , telephonenum = '" & offnum.Text & "', serviceopp = '" & servopp.Text & "', comserv = '" & comserv.Text & "', affiliations = '" & aff.Text & "', membernum = '" & membernum.Text & "', presnum = '" & prescontact.Text & "', applicant = '" & nameapp.Text & "', status = '" & currentstat & "' WHERE Identification = '" & idfen.Text & "';"
                    Using cmd2 As New OleDbCommand(querry2, conn)
                        cmd2.ExecuteNonQuery()
                    End Using
                End Using
                MsgBox("Success!")

                Try
                    Dim con As New OleDbConnection
                    Dim ds As New DataSet
                    Dim dt As New DataTable
                    Dim da As New OleDbDataAdapter

                    con.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""
                    con.Open()
                    ds.Tables.Add(dt)

                    da = New OleDbDataAdapter("SELECT * FROM Orga", con)
                    da.Fill(dt)
                    da.Update(dt)
                    dgview.DataSource = dt.DefaultView

                    Dim da2 As New OleDbDataAdapter
                    Dim dt2 As New DataTable
                    da2 = New OleDbDataAdapter("SELECT Organization,datereg,Officeadd FROM Orga", con)
                    da2.Fill(dt2)
                    da2.Update(dt2)
                    dgvprint.DataSource = dt2.DefaultView

                    con.Close()
                Catch ex As Exception

                End Try
            Catch ex As Exception
                MsgBox("Error! - " & ex.Message)
            End Try
        End If

    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs)

    End Sub

    Private Sub search_TextChanged(sender As Object, e As EventArgs) Handles search.TextChanged
        If search.Text = "@DELETE THIS@" Then
            Try
                Using conn4 As New OleDbConnection(dbsource)
                    conn4.Open()
                    Dim querry3 As String = "DELETE * FROM Orga WHERE Identification = '" & idfen.Text & "';"
                    Using cmd As New OleDbCommand(querry3, conn4)
                        Dim result As Integer = MessageBox.Show("Are you sure you want to delete " & org.Text & "", "DELETE PA!", MessageBoxButtons.YesNo)
                        If result = DialogResult.No Then
                            ' MessageBox.Show("No pressed")
                        ElseIf result = DialogResult.Yes Then
                            ' MessageBox.Show("Yes pressed")
                            cmd.ExecuteNonQuery()
                            MsgBox("Done!")
                            Button1.Enabled = True
                            Button3.Enabled = False
                            RadioButton1.Checked = False
                            RadioButton2.Checked = False
                            org.Text = ""
                            offadd.Text = ""
                            offnum.Text = ""
                            cellnum.Text = ""
                            datereg.Text = ""
                            objective.Text = ""
                            servopp.Text = ""
                            comserv.Text = ""
                            aff.Text = ""
                            nameapp.Text = ""
                            tbpos.Text = ""
                            membernum.Text = ""
                            prescontact.Text = ""
                            nameapp.Text = ""
                            idfen.Text = ""
                        End If

                    End Using
                End Using

            Catch ex As Exception
                MsgBox("Error! " & ex.Message)
            End Try
        End If

        If search.Text = "@DELETE ALL@" Then
            If membernum.Text = "2022562819" Then
                Try
                    Using conn4 As New OleDbConnection(dbsource)
                        conn4.Open()
                        Dim querry3 As String = "DELETE * FROM Orga "
                        Using cmd As New OleDbCommand(querry3, conn4)
                            Dim result As Integer = MessageBox.Show("Are you sure you want to delete ALL??", "Hindi na maiibabalik", MessageBoxButtons.YesNo)
                            If result = DialogResult.No Then
                                ' MessageBox.Show("No pressed")
                            ElseIf result = DialogResult.Yes Then
                                ' MessageBox.Show("Yes pressed")
                                cmd.ExecuteNonQuery()
                                MsgBox("Done!")
                                Button1.Enabled = True
                                Button3.Enabled = False
                                RadioButton1.Checked = False
                                RadioButton2.Checked = False
                                org.Text = ""
                                offadd.Text = ""
                                offnum.Text = ""
                                cellnum.Text = ""
                                datereg.Text = ""
                                objective.Text = ""
                                servopp.Text = ""
                                comserv.Text = ""
                                aff.Text = ""
                                nameapp.Text = ""
                                tbpos.Text = ""
                                membernum.Text = ""
                                prescontact.Text = ""
                                nameapp.Text = ""
                                idfen.Text = ""
                            End If

                        End Using
                    End Using

                Catch ex As Exception
                    MsgBox("Error! " & ex.Message)
                End Try
            End If
        End If


        If RadioButton1.Checked = True Then
            If search.Text = "#about!#" Then
                MsgBox("Justine Lejana" & Environment.NewLine & "BS Computer Engineer" & Environment.NewLine & "August 1 2019")
            End If
        End If

        oconsearch.Open()

        Dim dt As New DataTable
        Dim ds As New DataSet
        ds.Tables.Add(dt)
        Dim da As New OleDbDataAdapter

        da = New OleDbDataAdapter("Select * from Orga where Organization Like '%" & search.Text & "%'", oconsearch)
        da.Fill(dt)

        dgview.DataSource = dt.DefaultView

        oconsearch.Close()

    End Sub

    Private Sub Button2_Click_1(sender As Object, e As EventArgs)
        Dim temp As Integer = 0
        For i As Integer = 0 To dgview.RowCount - 1
            For j As Integer = 0 To dgview.ColumnCount - 1
                If dgview.Rows(i).Cells(j).Value.ToString = search.Text Then
                    MsgBox("Item found")
                    temp = 1
                End If
            Next
        Next
        If temp = 0 Then
            MsgBox("Item not found")
        End If
    End Sub

    Private Sub Label17_Click(sender As Object, e As EventArgs) Handles Label17.Click

    End Sub

    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles Button4.Click
        Button1.Enabled = True
        Button3.Enabled = False

        RadioButton1.Checked = False
        RadioButton2.Checked = False

        org.Text = ""
        offadd.Text = ""
        offnum.Text = ""
        cellnum.Text = ""
        datereg.Text = ""
        objective.Text = ""
        servopp.Text = ""
        comserv.Text = ""
        aff.Text = ""
        nameapp.Text = ""
        tbpos.Text = ""
        membernum.Text = ""
        prescontact.Text = ""
        nameapp.Text = ""
    End Sub

    Private Sub search_KeyDown(sender As Object, e As KeyEventArgs) Handles search.KeyDown

    End Sub

    Private Sub PictureBox1_Click(sender As Object, e As EventArgs) Handles PictureBox1.Click

    End Sub

    Private Sub GroupBox1_Enter(sender As Object, e As EventArgs) Handles GroupBox1.Enter

    End Sub

    Private Sub prescontact_KeyPress(sender As Object, e As KeyPressEventArgs) Handles prescontact.KeyPress
        If Asc(e.KeyChar) <> 8 Then
            If Asc(e.KeyChar) < 48 Or Asc(e.KeyChar) > 57 Then
                e.Handled = True
            End If
        End If
    End Sub

    Private Sub Button2_Click_2(sender As Object, e As EventArgs)

    End Sub

    Private Sub Panel1_Paint(sender As Object, e As PaintEventArgs) Handles Panel1.Paint

    End Sub

    Private Sub rbclass_CheckedChanged(sender As Object, e As EventArgs) Handles rbclass.CheckedChanged
        If rbclass.Checked = True Then
            ComboBox1.Visible = True

        Else
            ComboBox1.Visible = False

        End If
    End Sub

    Private Sub gtsearch_Click(sender As Object, e As EventArgs)
        Try
            Dim con As New OleDbConnection
            Dim ds As New DataSet
            Dim dt As New DataTable
            Dim da As New OleDbDataAdapter
            Dim da2 As New OleDbDataAdapter
            Dim dt2 As New DataTable

            con.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""
            con.Open()
            ds.Tables.Add(dt)

            da = New OleDbDataAdapter("SELECT * FROM Orga WHERE classification = '" & ComboBox1.Text & "'", con)
            da.Fill(dt)
            da.Update(dt)
            dgview.DataSource = dt.DefaultView

            Dim recordCount As Integer = 0
            For Each table As DataTable In ds.Tables
                recordCount += table.Rows.Count
                lbltotal.Text = recordCount.ToString()
            Next

            con.Close()
        Catch ex As Exception

        End Try

    End Sub

    Private Sub rborga_CheckedChanged(sender As Object, e As EventArgs) Handles rborga.CheckedChanged
        Try
            Dim con As New OleDbConnection
            Dim ds As New DataSet
            Dim dt As New DataTable
            Dim da As New OleDbDataAdapter
            Dim da2 As New OleDbDataAdapter
            Dim dt2 As New DataTable

            con.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""
            con.Open()
            ds.Tables.Add(dt)

            da = New OleDbDataAdapter("SELECT * FROM Orga", con)
            da.Fill(dt)
            dgview.DataSource = dt.DefaultView

            Dim recordCount As Integer = 0
            For Each table As DataTable In ds.Tables
                recordCount += table.Rows.Count
                lbltotal.Text = recordCount.ToString()
            Next


            con.Close()

        Catch ex As Exception

        End Try

    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ComboBox1.SelectedIndexChanged
        Try
            Dim con As New OleDbConnection
            Dim ds As New DataSet
            Dim dt As New DataTable
            Dim da As New OleDbDataAdapter

            con.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbpath & ""
            con.Open()
            ds.Tables.Add(dt)

            da = New OleDbDataAdapter("SELECT * FROM Orga WHERE classification = '" & ComboBox1.Text & "'", con)
            da.Fill(dt)
            da.Update(dt)
            dgview.DataSource = dt.DefaultView

            Dim da2 As New OleDbDataAdapter
            Dim dt2 As New DataTable
            da2 = New OleDbDataAdapter("SELECT Organization,datereg,Officeadd FROM Orga", con)
            da2.Fill(dt2)
            da2.Update(dt2)
            dgvprint.DataSource = dt2.DefaultView

            Dim recordCount As Integer = 0
            For Each table As DataTable In ds.Tables
                recordCount += table.Rows.Count
                lbltotal.Text = recordCount.ToString()
            Next

            con.Close()
        Catch ex As Exception

        End Try
    End Sub

    Private Sub objective_TextChanged(sender As Object, e As EventArgs) Handles objective.TextChanged

    End Sub

    Private Sub PrintDocument1_PrintPage(sender As Object, e As PrintPageEventArgs) Handles PrintDocument1.PrintPage
        e.Graphics.DrawImage(My.Resources.BG_Print, 0, 0)
        e.Graphics.DrawString("No. of Membership:", Label1.Font, Brushes.Black, 30, 235)
        e.Graphics.DrawString(membernum.Text, Label1.Font, Brushes.Black, 240, 235)
        e.Graphics.DrawString("Organization: ", Label1.Font, Brushes.Black, 30, 280)
        e.Graphics.DrawString(org.Text, New Font(Label1.Font, FontStyle.Bold), Brushes.Black, 200, 280)
        e.Graphics.DrawString("Office Address:", Label1.Font, Brushes.Black, 30, 310)
        e.Graphics.DrawString(offadd.Text, Label1.Font, Brushes.Black, 200, 310)
        e.Graphics.DrawString("Classification:", Label1.Font, Brushes.Black, 30, 340)
        e.Graphics.DrawString(classi.Text, Label1.Font, Brushes.Black, 200, 340)
        e.Graphics.DrawString("Telephone No.:", Label1.Font, Brushes.Black, 30, 370)
        e.Graphics.DrawString(offnum.Text, Label1.Font, Brushes.Black, 200, 370)
        e.Graphics.DrawString("Cellphone No.:", Label1.Font, Brushes.Black, 30, 400)
        e.Graphics.DrawString(cellnum.Text, Label1.Font, Brushes.Black, 200, 400)

        'Objective Testing Printing in New Line


        e.Graphics.DrawString("Objective:", Label1.Font, Brushes.Black, 30, 460)

        e.Graphics.DrawString(objective.Text, objective.Font, Brushes.Black, New Rectangle(40, 490, 800, 500), StringFormat.GenericTypographic)

        'Dim totalline As Integer = Convert.ToInt32(objective.Text.Length)
        'Dim cmptoli As Double = totalline / 70



        'Dim intgr As Integer = Integer.Parse(cmptoli.ToString.Split("."c)(0))

        'For index As Integer = 0 To intgr
        '    Select Case index
        '        Case 0
        '            If objective.Text.Length >= 70 Then
        '                e.Graphics.DrawString(objective.Text.Substring(0, 70).ToString(), Label1.Font, Brushes.Black, 50, 490)

        '            Else
        '                e.Graphics.DrawString(objective.Text.Substring(0).ToString(), Label1.Font, Brushes.Black, 50, 490)
        '            End If
        '        Case 1
        '            If objective.Text.Length >= 140 Then
        '                e.Graphics.DrawString(objective.Text.Substring(70, 70).ToString(), Label1.Font, Brushes.Black, 30, 520)
        '            Else
        '                e.Graphics.DrawString(objective.Text.Substring(70).ToString(), Label1.Font, Brushes.Black, 30, 520)
        '            End If

        '        Case 2
        '            If objective.Text.Length >= 210 Then
        '                e.Graphics.DrawString(objective.Text.Substring(140, 70).ToString(), Label1.Font, Brushes.Black, 30, 550)
        '            Else
        '                e.Graphics.DrawString(objective.Text.Substring(140).ToString(), Label1.Font, Brushes.Black, 30, 550)
        '            End If

        '        Case 3
        '            If objective.Text.Length >= 280 Then
        '                e.Graphics.DrawString(objective.Text.Substring(210, 70).ToString(), Label1.Font, Brushes.Black, 30, 583)
        '            Else
        '                e.Graphics.DrawString(objective.Text.Substring(210).ToString(), Label1.Font, Brushes.Black, 30, 583)
        '            End If

        '        Case 4
        '            If objective.Text.Length >= 350 Then
        '                e.Graphics.DrawString(objective.Text.Substring(280, 70).ToString(), Label1.Font, Brushes.Black, 30, 615)
        '            Else
        '                e.Graphics.DrawString(objective.Text.Substring(280).ToString(), Label1.Font, Brushes.Black, 30, 615)
        '            End If

        '    End Select
        'Next

        e.Graphics.DrawString("Name of Applicant:", Label1.Font, Brushes.Black, 30, 950)
        e.Graphics.DrawString(nameapp.Text, Label1.Font, Brushes.Black, 245, 950)
        e.Graphics.DrawString("Position:", Label1.Font, Brushes.Black, 30, 980)
        e.Graphics.DrawString(tbpos.Text, Label1.Font, Brushes.Black, 120, 980)
        e.Graphics.DrawString("Contact:", Label1.Font, Brushes.Black, 30, 1010)
        e.Graphics.DrawString(prescontact.Text, Label1.Font, Brushes.Black, 130, 1010)
        e.Graphics.DrawString("Community Serve:", Label1.Font, Brushes.Black, 30, 1035)
        e.Graphics.DrawString(comserv.Text, Label1.Font, Brushes.Black, 225, 1035)

        'e.Graphics.DrawString("Community Serve:", Label1.Font, Brushes.Black, 480, 980)
        'e.Graphics.DrawString(comserv.Text, Label1.Font, Brushes.Black, 700, 980)
        'e.Graphics.DrawString("Contact:", Label1.Font, Brushes.Black, 480, 1010)
        'e.Graphics.DrawString(prescontact.Text, Label1.Font, Brushes.Black, 580, 1010)
        e.Graphics.DrawString(idfen.Text, Label1.Font, Brushes.Black, 2, 13)


    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        PrintDocument1.DefaultPageSettings.Landscape = False
        PrintPreviewDialog1.Document = PrintDocument1
        PrintPreviewDialog1.ShowDialog()
    End Sub

    Private Sub Button6_Click(sender As Object, e As EventArgs) Handles Button6.Click
        PrintPreviewDialog2.Document = PrintDocument2
        PrintPreviewDialog2.ShowDialog()

    End Sub

    Private Sub membernum_TextChanged(sender As Object, e As EventArgs) Handles membernum.TextChanged

    End Sub

    Private Sub membernum_KeyPress(sender As Object, e As KeyPressEventArgs) Handles membernum.KeyPress
        If Asc(e.KeyChar) <> 8 Then
            If Asc(e.KeyChar) < 48 Or Asc(e.KeyChar) > 57 Then
                e.Handled = True
            End If
        End If
    End Sub

    Private Sub PrintDocument2_PrintPage(sender As Object, e As PrintPageEventArgs) Handles PrintDocument2.PrintPage
        Dim mRow As Integer = 0
        Dim newpage As Boolean = True

        With dgvprint
            Dim fmt As StringFormat = New StringFormat(StringFormatFlags.LineLimit)
            fmt.LineAlignment = StringAlignment.Center
            fmt.Trimming = StringTrimming.EllipsisCharacter
            Dim y As Single = 50
            Do While mRow < .RowCount
                Dim row As DataGridViewRow = .Rows(mRow)
                Dim x As Single = 50
                Dim h As Single = 0
                For Each cell As DataGridViewCell In row.Cells
                    Dim rc As RectangleF = New RectangleF(x, y, cell.Size.Width, cell.Size.Height)
                    e.Graphics.DrawRectangle(Pens.Black, rc.Left, rc.Top, rc.Width, rc.Height)
                    If (newpage) Then
                        e.Graphics.DrawString(dgvprint.Columns(cell.ColumnIndex).HeaderText, .Font, Brushes.Black, rc, fmt)
                    Else
                        e.Graphics.DrawString(dgvprint.Rows(cell.RowIndex).Cells(cell.ColumnIndex).FormattedValue.ToString(), .Font, Brushes.Black, rc, fmt)
                    End If
                    x += rc.Width
                    h = Math.Max(h, rc.Height)
                Next
                newpage = False
                y += h
                mRow += 1
                If y + h > e.MarginBounds.Bottom Then
                    e.HasMorePages = True
                    mRow -= 1
                    newpage = True
                    Exit Sub
                End If
            Loop
            mRow = 0
        End With

        'Dim posy As Integer
        'Dim posx As Integer
        'Dim sizew As Integer
        'Dim sizeh As Integer

        'e.Graphics.DrawRectangle(Pens.Black, 100, 5, 100, 50)

        'Dim bm As New Bitmap(Me.dgvprint.Width, Me.dgvprint.Height)
        '    dgvprint.DrawToBitmap(bm, New Rectangle(0, 0, Me.dgvprint.Width, Me.dgvprint.Height))
        '    e.Graphics.DrawImage(bm, 0, 0)

    End Sub

    Private Sub PrintPreviewDialog1_Load(sender As Object, e As EventArgs) Handles PrintPreviewDialog1.Load

    End Sub

    Private Sub org_TextChanged(sender As Object, e As EventArgs) Handles org.TextChanged
        org.Text.ToUpper()
    End Sub

    Private Sub Button2_Click_3(sender As Object, e As EventArgs)

    End Sub

    Private Sub Button2_Click_4(sender As Object, e As EventArgs) Handles Button2.Click
        Dim openprint As New PrintForm()
        openprint.ShowDialog()
    End Sub
End Class
