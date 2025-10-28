
Public Class TableCreation
    Dim BillType = New String(,) {{"January", "January"}, {"February", "February"}, {"March", "March"}, {"April", "April"}, {"May", "May"}, {"June", "June"}, {"July", "July"}, {"August", "August"}, {"September", "September"}, {"October", "October"}, {"November", "November"}, {"December", "December"}}
    Dim TransType = New String(,) {{"1", "Implementation"}, {"2", "License AMC"}, {"3", "Support AMC"}, {"4", "Consultant Charges"}, {"5", "Cloud Charges"}}
    Dim ProdType = New String(,) {{"1", "SAP B1"}, {"2", "SAP S/4 HANA"}, {"3", "Byd Design"}, {"4", "Mobile Application"}, {"5", "Web Application"}}
    Dim OStatus = New String(,) {{"P", "Planned"}, {"R", "Reserved"}, {"O", "On Hold"}}
    Dim Status1 = New String(,) {{"O", "Open"}, {"C", "Closed"}}
    Dim PayType = New String(,) {{"M", "Monthly"}, {"Q", "Quaterly"}, {"H", "Halfly"}, {"Y", "Yearly"}}
    Sub New()
        'If oCompany.UserSignature <> 1 Then Exit Sub

        Me.SpecificationMaster()
        'Me.AssignMaster()
        ' Me.TransactionDoc()
        Me.UDF()
        Me.WorkOrder()


    End Sub

#Region "      Specification Master        "

    Sub SpecificationMaster()
        Try
            Me.SpecificationMasterHead()
            If Not oGFun.UDOExists("SPM") Then
                Dim findAliasNDescription = New String(,) {{"Code", "Code"}, {"Name", "Spec. Description"}}
                oGFun.RegisterUDO("SPM", "Specificaiton Master", SAPbobsCOM.BoUDOObjType.boud_MasterData, findAliasNDescription, "INM_OSPM")
                findAliasNDescription = Nothing
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Sub SpecificationMasterHead()
        Try
            oGFun.CreateTable("INM_OSPM", "Specification Master", SAPbobsCOM.BoUTBTableType.bott_MasterData)

            oGFun.CreateUserFields("@INM_OSPM", "Remarks", "Remarks", SAPbobsCOM.BoFieldTypes.db_Memo, 800)
            oGFun.CreateUserFields("@INM_OSPM", "ItemCode", "Item Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_OSPM", "Date", "Date", SAPbobsCOM.BoFieldTypes.db_Date)

        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
#End Region

#Region "      Assign Master        "
    Sub AssignMaster()
        Try
            Me.AssignMasterHead()
            Me.AssignMasteChild()
            If Not oGFun.UDOExists("ASM") Then
                Dim findAliasNDescription = New String(,) {{"Code", "Doc No"}}
                oGFun.RegisterUDO("ASM", "Assign Master", SAPbobsCOM.BoUDOObjType.boud_MasterData, findAliasNDescription, "INM_OASM", "INM_ASM1")
                findAliasNDescription = Nothing
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Sub AssignMasterHead()
        Try

            'AssignMaster Table
            oGFun.CreateTable("INM_OASM", "Assignment Master", SAPbobsCOM.BoUTBTableType.bott_MasterData)

            oGFun.CreateUserFields("@INM_OASM", "CstmrId", "Customer Id", SAPbobsCOM.BoFieldTypes.db_Alpha, 100)
            oGFun.CreateUserFields("@INM_OASM", "CustName", "Customer Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 100)
            oGFun.CreateUserFields("@INM_OASM", "Date", "Date", SAPbobsCOM.BoFieldTypes.db_Date)
            Dim Status = New String(,) {{"P", "Planned"}, {"R", "Released"}}
            oGFun.CreateUserFieldsComboBox("@INM_OASM", "Status", "Status", SAPbobsCOM.BoFieldTypes.db_Alpha, 100)




        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
    Sub AssignMasteChild()
        Try
            oGFun.CreateTable("INM_ASM1", "Assignment Master", SAPbobsCOM.BoUTBTableType.bott_MasterDataLines)
            oGFun.CreateUserFields("@INM_ASM1", "IT_Code", "Item Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 100)
            oGFun.CreateUserFields("@INM_ASM1", "IT_Name", "Item Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 100)
            oGFun.CreateUserFields("@INM_ASM1", "IT_Quan", "Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 3)
            oGFun.CreateUserFields("@INM_ASM1", "IT_Price", "Price", SAPbobsCOM.BoFieldTypes.db_Float, 3)
            oGFun.CreateUserFields("@INM_ASM1", "IT_Total", "Total", SAPbobsCOM.BoFieldTypes.db_Float, 3)
        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

#End Region
#Region "      Demo Transasction Document        "


    Sub TransactionDoc()
        Try
            Me.TransactionDocHead()
            Me.TransactionChild()
            If Not oGFun.UDOExists("DTD") Then
                Dim findAliasNDescription = New String(,) {{"DocNum", "Doc No"}, {"U_Date", "Document Date"}, {"U_CardCode", "CardCode"}}
                oGFun.RegisterUDO("DTD", "Demo Transasction Document", SAPbobsCOM.BoUDOObjType.boud_Document, findAliasNDescription, "INM_ODTD", "INM_DTD1")
                findAliasNDescription = Nothing
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Sub TransactionDocHead()
        Try
            oGFun.CreateTable("INM_ODTD", "Demo Transasction Document", SAPbobsCOM.BoUTBTableType.bott_Document)

            oGFun.CreateUserFields("@INM_ODTD", "CardCode", "Customer Id", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("@INM_ODTD", "CardName", "Customer Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 70)
            oGFun.CreateUserFields("@INM_ODTD", "Type", "Customer Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 70)
            oGFun.CreateUserFields("@INM_ODTD", "Remarks", "Remarks", SAPbobsCOM.BoFieldTypes.db_Memo, 700)
            oGFun.CreateUserFields("@INM_ODTD", "Date", "Date", SAPbobsCOM.BoFieldTypes.db_Date)
            oGFun.CreateUserFields("@INM_ODTD", "SlsOrdr", "Sales Order No", SAPbobsCOM.BoFieldTypes.db_Alpha, 40)
            oGFun.CreateUserFields("@INM_ODTD", "DocEntry", "DocEntry", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_ODTD", "Total", "Total", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Sum)
            oGFun.CreateUserFields("@INM_ODTD", "TaxTotal", "Total Tax", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Sum)
            oGFun.CreateUserFields("@INM_ODTD", "TotalAmt", "Total Amount", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Sum)
            oGFun.CreateUserFieldsComboBox("@INM_ODTD", "Status", "Status", SAPbobsCOM.BoFieldTypes.db_Alpha, 1, SAPbobsCOM.BoFldSubTypes.st_None, "", Status1)

        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
    Sub TransactionChild()
        Try
            oGFun.CreateTable("INM_DTD1", "Demo detail", SAPbobsCOM.BoUTBTableType.bott_DocumentLines)
            oGFun.CreateUserFields("@INM_DTD1", "ItemCode", "Item Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_DTD1", "ItemName", "Item Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("@INM_DTD1", "Qty", "Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)
            oGFun.CreateUserFields("@INM_DTD1", "DQty", "Delivered Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)
            oGFun.CreateUserFields("@INM_DTD1", "RQty", "Remaining Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)
            oGFun.CreateUserFields("@INM_DTD1", "Price", "Price", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Price)
            oGFun.CreateUserFields("@INM_DTD1", "Total", "Total", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Sum)
            oGFun.CreateUserFields("@INM_DTD1", "Code", "Tax Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_DTD1", "Rate", "Tax Rate", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Rate)
        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
#End Region

#Region "      WORK ORDER Document        "
    Sub WorkOrder()
        Try
            Me.WorkOrderHead()
            Me.WorkOrderChild()
            Me.WorkOrderChild1()
            If Not oGFun.UDOExists("WOR") Then
                Dim findAliasNDescription = New String(,) {{"DocNum", "Doc No"}, {"U_Date", "Document Date"}}
                oGFun.RegisterUDO("WOR", "Demo Transasction Document", SAPbobsCOM.BoUDOObjType.boud_Document, findAliasNDescription, "INM_OWOR", "INM_WOR1", "INM_WOR2")
                findAliasNDescription = Nothing
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub

    Sub WorkOrderHead()
        Try
            oGFun.CreateTable("INM_OWOR", "Work Order", SAPbobsCOM.BoUTBTableType.bott_Document)

            oGFun.CreateUserFields("@INM_OWOR", "ItmCode", "Item Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("@INM_OWOR", "ItmName", "Item Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 70)
            oGFun.CreateUserFields("@INM_OWOR", "Remarks", "Remarks", SAPbobsCOM.BoFieldTypes.db_Memo, 700)
            oGFun.CreateUserFields("@INM_OWOR", "Date", "Date", SAPbobsCOM.BoFieldTypes.db_Date)
            oGFun.CreateUserFields("@INM_OWOR", "SlsOrdr", "Sales Order No", SAPbobsCOM.BoFieldTypes.db_Alpha, 40)
            oGFun.CreateUserFields("@INM_OWOR", "DocEntry", "DocEntry", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_OWOR", "OQty", "Order Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)
            '  oGFun.CreateUserFields("@INM_OWOR", "OrdrQty", "Order Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)
            'oGFun.CreateUserFieldsComboBox("@INM_OWOR", "MStatus", "Status", SAPbobsCOM.BoFieldTypes.db_Alpha, 1, SAPbobsCOM.BoFldSubTypes.st_None, "", MStatus, "P")
            oGFun.CreateUserFieldsComboBox("@INM_OWOR", "OStatus", "Order Status", SAPbobsCOM.BoFieldTypes.db_Alpha, 1, SAPbobsCOM.BoFldSubTypes.st_None, "", OStatus, "P")
            oGFun.CreateUserFields("@INM_OWOR", "TotalAmt", "Total Amount", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Sum)

        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
    Sub WorkOrderChild()
        Try
            oGFun.CreateTable("INM_WOR1", "Work Order detail1", SAPbobsCOM.BoUTBTableType.bott_DocumentLines)
            oGFun.CreateUserFields("@INM_WOR1", "ItemCode", "Item Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_WOR1", "Parent", "Parent Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_WOR1", "ItemName", "Item Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("@INM_WOR1", "Level", "Level", SAPbobsCOM.BoFieldTypes.db_Numeric)
            oGFun.CreateUserFields("@INM_WOR1", "Qty", "Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)
            oGFun.CreateUserFields("@INM_WOR1", "PQty", "Planned Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)

            'oGFun.CreateUserFields("@INM_WOR1", "Total", "Total", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Sum)
            'oGFun.CreateUserFields("@INM_WOR1", "Code", "Tax Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            'oGFun.CreateUserFields("@INM_WOR1", "Rate", "Tax Rate", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Rate)
            oGFun.CreateUserFields("@INM_OWOR", "Notes", "Notes", SAPbobsCOM.BoFieldTypes.db_Memo, 10000)



        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
    Sub WorkOrderChild1()
        Try
            oGFun.CreateTable("INM_WOR2", "Work Order detail2", SAPbobsCOM.BoUTBTableType.bott_DocumentLines)
            oGFun.CreateUserFields("@INM_WOR2", "CardCode", "Card Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_WOR2", "CardName", "Card Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_WOR2", "DocDate", "Doc Date", SAPbobsCOM.BoFieldTypes.db_Date)
            oGFun.CreateUserFields("@INM_WOR2", "ItemCode", "Item Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 30)
            oGFun.CreateUserFields("@INM_WOR2", "ItemName", "Item Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("@INM_WOR2", "Qty", "Quantity", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)
            oGFun.CreateUserFields("@INM_WOR2", "Price", "Price", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Price)
            oGFun.CreateUserFields("@INM_WOR2", "Total", "Total", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Sum)



        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        End Try
    End Sub
#End Region

#Region "....UDF...."
    Sub UDF()
        Try

            oGFun.CreateUserFields("RDR1", "BlkInvQty", "BlkInvQty", SAPbobsCOM.BoFieldTypes.db_Float, 0, SAPbobsCOM.BoFldSubTypes.st_Quantity)


            oGFun.CreateUserFields("OINV", "BaseType", "BaseType", SAPbobsCOM.BoFieldTypes.db_Alpha, 20)
            oGFun.CreateUserFields("OINV", "BaseEntry", "BaseEntry", SAPbobsCOM.BoFieldTypes.db_Alpha, 20)
            oGFun.CreateUserFields("INV1", "BaseEntry", "BaseEntry", SAPbobsCOM.BoFieldTypes.db_Alpha, 20)
            oGFun.CreateUserFields("INV1", "BaseNum", "BaseNum", SAPbobsCOM.BoFieldTypes.db_Alpha, 20)
            oGFun.CreateUserFields("INV1", "BaseType", "BaseType", SAPbobsCOM.BoFieldTypes.db_Alpha, 20)
            oGFun.CreateUserFields("INV1", "BaseLine", "BaseLine", SAPbobsCOM.BoFieldTypes.db_Alpha, 5)

            oGFun.CreateUserFieldsComboBox("RDR1", "BillingMonth", "BillingMonth", SAPbobsCOM.BoFieldTypes.db_Alpha, 20, SAPbobsCOM.BoFldSubTypes.st_None, "", BillType, "January")
            oGFun.CreateUserFieldsComboBox("ORDR", "TransType", "Transaction Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 1, SAPbobsCOM.BoFldSubTypes.st_None, "", TransType, "1")
            oGFun.CreateUserFieldsComboBox("ORDR", "ProdType", "Product Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 1, SAPbobsCOM.BoFldSubTypes.st_None, "", ProdType, "1")
            oGFun.CreateUserFieldsComboBox("ORDR", "PayType", "Payment Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 1, SAPbobsCOM.BoFldSubTypes.st_None, "", PayType, "")

            oGFun.CreateUserFields("OCRD", "Accounts_MailID", "Accounts Manager MailID", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("OCRD", "CEO_MailID", "CEO MailID", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("OCRD", "Project_MailID", "Project Manager MailID", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("OCRD", "Delivery_MailID", "Delivery Head MailID", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("OCRD", "AdminMailID", "Administrator MailID", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)
            oGFun.CreateUserFields("OCRD", "CustAccMailID", "Customer Accounts MailID", SAPbobsCOM.BoFieldTypes.db_Alpha, 50)


        Catch ex As Exception
            oGFun.Msg("UDF Table creation Failed: " & ex.Message, "M", "W")
        Finally
        End Try
    End Sub

#End Region


End Class

