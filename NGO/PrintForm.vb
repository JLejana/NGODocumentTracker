Public Class PrintForm
    Private Sub CrystalReportViewer1_Load(sender As Object, e As EventArgs)
        CrystalReportViewer1.ReportSource = Application.StartupPath + "\CrystalReport1.rpt"
        CrystalReportViewer1.Refresh()
        CrystalReportViewer1.RefreshReport()
    End Sub

    Private Sub CrystalReportViewer1_Load_1(sender As Object, e As EventArgs) Handles CrystalReportViewer1.Load

    End Sub
End Class