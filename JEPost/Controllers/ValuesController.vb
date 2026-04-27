Imports System.Net
Imports System.Web.Http
Imports System.IO
Imports Newtonsoft.Json
Imports SAPbobsCOM

Public Class ValuesController
    Inherits ApiController
    Dim oCompany As SAPbobsCOM.Company = New SAPbobsCOM.Company()
    ' GET api/values
    Public Function GetValues() As IEnumerable(Of String)
        Return New String() {"value1", "value2"}
    End Function

    ' GET api/values/5
    Public Function GetValue(ByVal id As Integer) As String
        Return "value"
    End Function

    ' POST api/values
    Public Sub PostValue(<FromBody()> ByVal value As String)

    End Sub

    ' PUT api/values/5
    Public Sub PutValue(ByVal id As Integer, <FromBody()> ByVal value As String)

    End Sub

    ' DELETE api/values/5
    Public Sub DeleteValue(ByVal id As Integer)

    End Sub
    Public Sub AddToFile(ByVal contents As String)
        Try
            Dim Getdate As String = DateTime.Now.ToString("yyyyMMdd")
            Using SW As StreamWriter = New StreamWriter(System.Configuration.ConfigurationSettings.AppSettings("Logifile") & "_" & Getdate & ".txt", True)
                SW.WriteLine(contents)
            End Using
        Catch ex As Exception
            AddToFile("Error : AddToFile Exception Error : " & ex.Message + System.DateTime.Now())
        End Try
    End Sub
    Public Function ConectiontoSBOHO(ByVal Server As String, ByVal ServerType As String, ByVal CompanyDB As String,
                               ByVal SAPUserName As String, ByVal SAPPassword As String, ByVal oCompany As SAPbobsCOM.Company)

        Try
            oCompany.Server = Server
            oCompany.DbServerType = BoDataServerTypes.dst_MSSQL2019
            oCompany.CompanyDB = CompanyDB
            oCompany.UseTrusted = False
            oCompany.UserName = SAPUserName
            oCompany.Password = SAPPassword

            If oCompany.Connect <> 0 Then

                AddToFile("Error : Error in Connection : " & oCompany.GetLastErrorDescription + System.DateTime.Now())
                AddToFile("Error : Error in Connection : " & oCompany.GetLastErrorCode)
                Return False

            Else

                AddToFile("Connected To: " & CompanyDB & " " & oCompany.CompanyName + "" + System.DateTime.Now() & vbCrLf)
                Return True

            End If

        Catch ex As Exception
            AddToFile(ex.Message & vbCrLf)
            Return False
        End Try

    End Function
    <HttpPost>
    Public Function JEPosting(ByVal value As Object)
        AddToFile(" Connecting to the database....... : " & System.DateTime.Now)
        Try

            Dim SAPServer As String = System.Configuration.ConfigurationManager.AppSettings("SAPServer")
            Dim SAPServerType As String = System.Configuration.ConfigurationManager.AppSettings("SAPDbType")
            Dim SAPCompanyDB As String = System.Configuration.ConfigurationManager.AppSettings("SAPCompanyDB")

            Dim SAPUserName As String = System.Configuration.ConfigurationManager.AppSettings("SAPUserName")
            Dim SAPPassword As String = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")

            If Me.ConectiontoSBOHO(SAPServer.Trim, SAPServerType.Trim, SAPCompanyDB.Trim, SAPUserName.Trim, SAPPassword.Trim, oCompany) = True Then

                Dim IJEPSTData As ClsJepost.headecls = JsonConvert.DeserializeObject(Of ClsJepost.headecls)(value.ToString)
                Dim IJEPST As List(Of ClsJepost.Clsjeline)
                IJEPST = New List(Of ClsJepost.Clsjeline)()
                Dim oJE As SAPbobsCOM.JournalEntries = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oJournalEntries)

                oJE.ReferenceDate = IJEPSTData.DocDate      ' Posting date
                oJE.TaxDate = IJEPSTData.TaxDate            ' Document date
                oJE.DueDate = IJEPSTData.DocDueDate         ' Due date

                For i As Integer = 0 To IJEPSTData.lines.Count - 1

                    Dim line As ClsJepost.Clsjeline = IJEPSTData.lines(i)

                    oJE.Lines.AccountCode = line.AccountCode
                    oJE.Lines.Debit = line.Debit
                    oJE.Lines.Credit = line.Credit
                    oJE.Lines.Add()
                    If line.SubLines IsNot Nothing Then

                        For Each Subl In line.SubLines

                            Dim accountcode = Subl.AccountCode
                            Dim credit = Subl.Credit

                            AddToFile("SubLine Info: " & accountcode & " Amount: " & credit)

                        Next
                    End If
                Next

                If oJE.Add = 0 Then
                    Dim docEntry As String = oCompany.GetNewObjectKey()
                    AddToFile("JE Created Successfully. DocEntry: " & docEntry & "  " & System.DateTime.Now)
                    Return Ok("JE Created Successfully. DocEntry: " & docEntry)
                Else
                    AddToFile("JE NOT POSTED" & System.DateTime.Now & oCompany.GetLastErrorDescription)
                    'objMain.objApplication.StatusBar.SetText("Failed to create Item AME & oOtherCompany.GetLastErrorDescription, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                    Return ("JE NOT POSTED" & System.DateTime.Now & " Error : " & oCompany.GetLastErrorDescription)
                End If

            End If

        Catch ex As Exception
            ' Exception handling
            AddToFile("Exception in CreateARInvoice: " & ex.Message & " - " & DateTime.Now.ToString())
            Return InternalServerError(ex)
        End Try
    End Function
    '<HttpGet>
    'Public Function GetJEByQuery(ByVal docEntry As Integer) As IHttpActionResult

    '    Try
    '        Dim SAPServer As String = System.Configuration.ConfigurationManager.AppSettings("SAPServer")
    '        Dim SAPServerType As String = System.Configuration.ConfigurationManager.AppSettings("SAPDbType")
    '        Dim SAPCompanyDB As String = System.Configuration.ConfigurationManager.AppSettings("SAPCompanyDB")

    '        Dim SAPUserName As String = System.Configuration.ConfigurationManager.AppSettings("SAPUserName")
    '        Dim SAPPassword As String = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")

    '        If Me.ConectiontoSBOHO(SAPServer.Trim, SAPServerType.Trim, SAPCompanyDB.Trim, SAPUserName.Trim, SAPPassword.Trim, oCompany) = True Then
    '            Dim oRS As SAPbobsCOM.Recordset =
    '            oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


    '            Dim query As String = "SELECT TransId, RefDate, TaxDate, DueDate FROM OJDT WHERE TransId = " & docEntry

    '            oRS.DoQuery(query)

    '            If oRS.RecordCount = 0 Then
    '                Return NotFound()
    '            End If
    '            Dim Headers As New List(Of Object)

    '            Dim DocNo As Integer = oRS.Fields.Item("TransId").Value
    '            Dim PostDate As Date = oRS.Fields.Item("RefDate").Value
    '            Dim DocumentDate As Date = oRS.Fields.Item("TaxDate").Value
    '            Dim DueDate As Date = oRS.Fields.Item("DueDate").Value
    '            Return Ok(Headers)

    '            Dim lineQuery As String = "SELECT Account, Debit, Credit FROM JDT1 WHERE TransId = " & docEntry
    '            Dim oRSLine As SAPbobsCOM.Recordset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
    '            oRSLine.DoQuery(lineQuery)

    '            Dim lines As New List(Of Object)

    '            While Not oRSLine.EoF

    '                lines.Add(New With {
    '                    .AccountCode = oRSLine.Fields.Item("Account").Value,
    '                    .Debit = oRSLine.Fields.Item("Debit").Value,
    '                    .Credit = oRSLine.Fields.Item("Credit").Value
    '                })

    '                oRSLine.MoveNext()
    '            End While

    '            Return Ok(lines)
    '        End If
    '    Catch ex As Exception
    '        Return InternalServerError(ex)
    '    End Try

    'End Function
    <HttpGet>
    Public Function GetJE(ByVal docEntry As Integer) As IHttpActionResult

        Try
            Dim SAPServer As String = System.Configuration.ConfigurationManager.AppSettings("SAPServer")
            Dim SAPServerType As String = System.Configuration.ConfigurationManager.AppSettings("SAPDbType")
            Dim SAPCompanyDB As String = System.Configuration.ConfigurationManager.AppSettings("SAPCompanyDB")

            Dim SAPUserName As String = System.Configuration.ConfigurationManager.AppSettings("SAPUserName")
            Dim SAPPassword As String = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")

            If Me.ConectiontoSBOHO(SAPServer.Trim, SAPServerType.Trim, SAPCompanyDB.Trim, SAPUserName.Trim, SAPPassword.Trim, oCompany) = True Then

                ' 🔹 Header Recordset
                Dim oRS As SAPbobsCOM.Recordset =
                    oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                oRS.DoQuery("SELECT TransId, RefDate, TaxDate, DueDate FROM OJDT WHERE TransId = " & docEntry)

                If oRS.RecordCount = 0 Then
                    Return NotFound()
                End If

                ' 🔹 Create header object
                Dim result As New ClsJepost.headecls
                result.DocNo = oRS.Fields.Item("TransId").Value
                result.DocDate = oRS.Fields.Item("RefDate").Value
                result.TaxDate = oRS.Fields.Item("TaxDate").Value
                result.DocDueDate = oRS.Fields.Item("DueDate").Value

                ' 🔹 Lines Recordset
                Dim oRSLine As SAPbobsCOM.Recordset =
                    oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                oRSLine.DoQuery("SELECT Account, Debit, Credit FROM JDT1 WHERE TransId = " & docEntry)

                result.lines = New List(Of ClsJepost.Clsjeline)

                ' 🔹 Simple FOR LOOP
                For i As Integer = 0 To oRSLine.RecordCount - 1

                    Dim line As New ClsJepost.Clsjeline

                    line.AccountCode = oRSLine.Fields.Item("Account").Value
                    line.Debit = oRSLine.Fields.Item("Debit").Value
                    line.Credit = oRSLine.Fields.Item("Credit").Value

                    line.SubLines = New List(Of ClsJepost.SubLine)

                    Dim sbline As New ClsJepost.SubLine


                    sbline.AccountCode = "100"   ' safer for now
                    sbline.Credit = "1020"

                    line.SubLines.Add(sbline)


                    result.lines.Add(line)

                    oRSLine.MoveNext()
                Next

                ' 🔹 Return SAME FORMAT
                Return Ok(result)

            End If

        Catch ex As Exception
            Return InternalServerError(ex)
        End Try

    End Function
    '<HttpPost>
    'Public Function GoodsIssuePosting(ByVal value As Object)
    '    AddToFile("Connecting to the database....... : " & System.DateTime.Now)
    '    Try
    '        Dim SAPServer As String = System.Configuration.ConfigurationManager.AppSettings("SAPServer")
    '        Dim SAPServerType As String = System.Configuration.ConfigurationManager.AppSettings("SAPDbType")
    '        Dim SAPCompanyDB As String = System.Configuration.ConfigurationManager.AppSettings("SAPCompanyDB")
    '        Dim SAPUserName As String = System.Configuration.ConfigurationManager.AppSettings("SAPUserName")
    '        Dim SAPPassword As String = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")

    '        If Me.ConectiontoSBOHO(SAPServer.Trim, SAPServerType.Trim, SAPCompanyDB.Trim, SAPUserName.Trim, SAPPassword.Trim, oCompany) = True Then

    '            ' Deserialize header and line data
    '            Dim GIData As ClsGoodsIssue.headecls = JsonConvert.DeserializeObject(Of ClsGoodsIssue.headecls)(value.ToString)
    '            Dim oGI As SAPbobsCOM.Documents = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInventoryGenExit)

    '            ' Header fields
    '            oGI.DocDate = GIData.DocDate
    '            oGI.TaxDate = GIData.TaxDate
    '            oGI.DocDueDate = GIData.DocDueDate
    '            oGI.Comments = GIData.Comments

    '            ' Lines
    '            For i As Integer = 0 To GIData.lines.Count - 1
    '                Dim line As ClsGoodsIssue.Clsgiline = GIData.lines(i)

    '                oGI.Lines.ItemCode = line.ItemCode
    '                oGI.Lines.Quantity = line.Quantity
    '                oGI.Lines.WarehouseCode = line.WhsCode
    '                oGI.Lines.AccountCode = line.AccountCode
    '                oGI.Lines.UnitPrice = line.Price
    '                oGI.Lines.Add()

    '                If line.BatchNumbers IsNot Nothing Then
    '                    For Each Batch In line.BatchNumbers
    '                        oGI.Lines.BatchNumbers.BatchNumber = Batch.BatchNumber
    '                        oGI.Lines.BatchNumbers.Quantity = Batch.Quantity
    '                        oGI.Lines.BatchNumbers.Add()
    '                        AddToFile("Batch Info: " & Batch.BatchNumber & " Qty: " & Batch.Quantity)
    '                    Next
    '                End If
    '            Next

    '            ' Add document
    '            If oGI.Add = 0 Then
    '                Dim docEntry As String = oCompany.GetNewObjectKey()
    '                AddToFile("Goods Issue Created Successfully. DocEntry: " & docEntry & "  " & System.DateTime.Now)
    '                Return Ok("Goods Issue Created Successfully. DocEntry: " & docEntry)
    '            Else
    '                AddToFile("Goods Issue NOT POSTED " & System.DateTime.Now & " Error : " & oCompany.GetLastErrorDescription)
    '                Return ("Goods Issue NOT POSTED " & System.DateTime.Now & " Error : " & oCompany.GetLastErrorDescription)
    '            End If
    '        End If

    '    Catch ex As Exception
    '        AddToFile("Exception in GoodsIssuePosting: " & ex.Message & " - " & DateTime.Now.ToString())
    '        Return InternalServerError(ex)
    '    End Try
    'End Function

End Class
