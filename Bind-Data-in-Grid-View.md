   Public Sub FillGridViewData(ByVal strQuery As String, ByVal gvGridView As GridView)

        Dim ds As New Data.DataSet

        Try

            ds = clsOdbc.getDataSet(strQuery)
            If (ds.Tables(0).Rows.Count > 0) Then
                gvGridView.DataSource = ds
                gvGridView.DataBind()
            Else
                CommonMessages.ShowAlertMessage("Sorry, No Records Found!")
                gvGridView.DataSource = Nothing
                gvGridView.DataBind()
            End If
        Catch ex As Exception

        Finally
            ds.Dispose()
        End Try

    End Sub