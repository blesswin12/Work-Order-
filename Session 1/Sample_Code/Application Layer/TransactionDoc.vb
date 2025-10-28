Public Class TransactionDoc
    Dim frmTransactionDoc As SAPbouiCOM.Form
    Dim oDBDSHeader, oDBDDetails As SAPbouiCOM.DBDataSource
    Dim oMatItem As SAPbouiCOM.Matrix
    Dim Bool As Boolean = False
    Dim UDOID As String = "DTD"

    Sub LoadTransactionDoc()
        Try
            oGFun.LoadXML(frmTransactionDoc, TransactionDocFormID, TransactionDocXML)
            frmTransactionDoc = oApplication.Forms.Item(TransactionDocFormID)
            oDBDSHeader = frmTransactionDoc.DataSources.DBDataSources.Item("@INM_ODTD")
            oDBDDetails = frmTransactionDoc.DataSources.DBDataSources.Item("@INM_DTD1")
            oMatItem = frmTransactionDoc.Items.Item("mx_item").Specific
            Me.DefineModesForFields()
            Me.InitForm()
        Catch ex As Exception
            oGFun.StatusBarErrorMsg("Load -- Demo Transaction Doc -- Failed : " & ex.Message)
        Finally
        End Try
    End Sub

    Sub InitForm()
        Try
            frmTransactionDoc.Freeze(True)
            oGFun.LoadDocumentDate(frmTransactionDoc.Items.Item("t_Date").Specific) ' Load Document Date
            oGFun.LoadComboBoxSeries(frmTransactionDoc.Items.Item("c_series").Specific, UDOID) ' Load the Combo Box Series)

            oGFun.SetNewLine(oMatItem, oDBDDetails)

            frmTransactionDoc.ActiveItem = "t_CardCode"
            SetMatrixEditable(False)



            frmTransactionDoc.Freeze(False)
        Catch ex As Exception
            oApplication.StatusBar.SetText("InitForm Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
            frmTransactionDoc.Freeze(False)
        Finally
        End Try
    End Sub

    Sub DefineModesForFields()
        Try
            frmTransactionDoc.Items.Item("t_CardCode").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
        Catch ex As Exception
            oApplication.StatusBar.SetText("DefineModesForFields Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
    Sub LoadSalesOrder_Items(SalesOrdeerEntry As String)
        Try
            'Dim Str As String = "Select B.ItemCode,B.Dscription,B.Quantity,B.Price,B.TaxCode,C.Rate,B.LineTotal from ORDR A,RDR1 B,OSTA C Where A.DocEntry=B.DocEntry and A.DocEntry='" & SalesOrdeerEntry & "' and B.TaxCode=C.Code"
            Dim Str As String = "Select B.ItemCode,B.Dscription,B.Quantity,B.Price,B.TaxCode,B.LineTotal from ORDR A,RDR1 B Where A.DocEntry=B.DocEntry and A.DocEntry='" & SalesOrdeerEntry & "'"

            Dim Rset As SAPbobsCOM.Recordset = oGFun.DoQuery(Str)
            If Rset.RecordCount > 0 Then
                Rset.MoveFirst()
                oMatItem.FlushToDataSource()
                For i As Integer = 1 To Rset.RecordCount
                    oDBDDetails.InsertRecord(oDBDDetails.Size)
                    oDBDDetails.Offset = oDBDDetails.Size - 1
                    oDBDDetails.SetValue("LineID", oDBDDetails.Offset, oDBDDetails.Size)
                    oDBDDetails.SetValue("U_ItemCode", oDBDDetails.Offset, Rset.Fields.Item("ItemCode").Value)
                    oDBDDetails.SetValue("U_ItemName", oDBDDetails.Offset, Rset.Fields.Item("Dscription").Value)
                    oDBDDetails.SetValue("U_Qty", oDBDDetails.Offset, Rset.Fields.Item("Quantity").Value)
                    oDBDDetails.SetValue("U_Price", oDBDDetails.Offset, Rset.Fields.Item("Price").Value)
                    oDBDDetails.SetValue("U_Code", oDBDDetails.Offset, Rset.Fields.Item("TaxCode").Value)
                    'oDBDDetails.SetValue("U_Rate", oDBDDetails.Offset, Rset.Fields.Item("Rate").Value)
                    oDBDDetails.SetValue("U_Total", oDBDDetails.Offset, Rset.Fields.Item("LineTotal").Value)

                    Rset.MoveNext()
                Next
                oMatItem.LoadFromDataSource()
                CalculateColumnTotal()
                Dim TaxAmount As Double = oDBDSHeader.GetValue("U_TaxTotal", 0)
                Dim TotalAmount As Double = oDBDSHeader.GetValue("U_Total", 0)
                TotalAmount += TaxAmount
                oDBDSHeader.SetValue("U_TotalAmt", 0, CDbl(TotalAmount))
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText("LoadSalesOrder_Items Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
    Sub LoadSalesOrdr_Delivery(Document As Integer)
        Try
            Dim Str As String = "Exec sp_GetOpenSalesOrders '" & Document & "'"
            Dim Rset As SAPbobsCOM.Recordset = oGFun.DoQuery(Str)
            oMatItem.Clear()
            oDBDDetails.Clear()

            If Rset.RecordCount > 0 Then
                Rset.MoveFirst()

                For i As Integer = 1 To Rset.RecordCount
                    oDBDDetails.InsertRecord(oDBDDetails.Size)
                    oDBDDetails.Offset = oDBDDetails.Size - 1
                    oDBDDetails.SetValue("LineID", oDBDDetails.Offset, oDBDDetails.Size)
                    oDBDDetails.SetValue("U_ItemCode", oDBDDetails.Offset, Rset.Fields.Item("ItemCode").Value)
                    oDBDDetails.SetValue("U_ItemName", oDBDDetails.Offset, Rset.Fields.Item("Dscription").Value)
                    oDBDDetails.SetValue("U_Qty", oDBDDetails.Offset, Rset.Fields.Item("Quantity").Value)

                    oDBDDetails.SetValue("U_RQty", oDBDDetails.Offset, Rset.Fields.Item("BalanceQty").Value)
                    oDBDDetails.SetValue("U_DQty", oDBDDetails.Offset, Rset.Fields.Item("BalanceQty").Value)
                    oDBDDetails.SetValue("U_Price", oDBDDetails.Offset, Rset.Fields.Item("Price").Value)
                    oDBDDetails.SetValue("U_Code", oDBDDetails.Offset, Rset.Fields.Item("TaxCode").Value)
                    'oDBDDetails.SetValue("U_Rate", oDBDDetails.Offset, Rset.Fields.Item("Rate").Value)
                    oDBDDetails.SetValue("U_Total", oDBDDetails.Offset, Rset.Fields.Item("LineTotal").Value)

                    Rset.MoveNext()
                Next
                oMatItem.LoadFromDataSource()
                CalculateColumnTotal()



            End If


        Catch ex As Exception
            oApplication.StatusBar.SetText("LoadSalesOrder_Delivery Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
    Sub LoadSalesDelivery(Document As String)
        Try

            Dim Str1 As String = "Exec BalanceInquiry"
            Dim Rset As SAPbobsCOM.Recordset = oGFun.DoQuery(Str1)
            If Rset.RecordCount > 0 Then
                Rset.MoveFirst()
                oMatItem.FlushToDataSource()
                For i As Integer = 1 To Rset.RecordCount
                    oDBDDetails.InsertRecord(oDBDDetails.Size)
                    oDBDDetails.Offset = oDBDDetails.Size - 1
                    oDBDDetails.SetValue("LineID", oDBDDetails.Offset, oDBDDetails.Size)
                    oDBDDetails.SetValue("U_ItemCode", oDBDDetails.Offset, Rset.Fields.Item("ItemCode").Value)
                    oDBDDetails.SetValue("U_ItemName", oDBDDetails.Offset, Rset.Fields.Item("Dscription").Value)
                    oDBDDetails.SetValue("U_Qty", oDBDDetails.Offset, Rset.Fields.Item("Quantity").Value)
                    oDBDDetails.SetValue("U_DQty", oDBDDetails.Offset, Rset.Fields.Item("DeliveredQty").Value)
                    oDBDDetails.SetValue("U_RQty", oDBDDetails.Offset, Rset.Fields.Item("BalanceQty").Value)
                    oDBDDetails.SetValue("U_Price", oDBDDetails.Offset, Rset.Fields.Item("Price").Value)
                    oDBDDetails.SetValue("U_Code", oDBDDetails.Offset, Rset.Fields.Item("TaxCode").Value)
                    'oDBDDetails.SetValue("U_Rate", oDBDDetails.Offset, Rset.Fields.Item("Rate").Value)
                    oDBDDetails.SetValue("U_Total", oDBDDetails.Offset, Rset.Fields.Item("LineTotal").Value)

                    Rset.MoveNext()
                Next
                oMatItem.LoadFromDataSource()
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText("LoadSalesDelivery Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub

    Sub SetMatrixEditable(isEditable As Boolean)
        Try
            For i As Integer = 1 To oMatItem.Columns.Count
                If oMatItem.Columns.Item(i) IsNot Nothing Then
                    oMatItem.Columns.Item(i).Editable = isEditable
                End If
            Next
        Catch ex As Exception
            oApplication.StatusBar.SetText("SetMatrixEditable Failed: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None)
        End Try
    End Sub

    Function ValidateAll() As Boolean
        Try

            'Specification No
            If frmTransactionDoc.Items.Item("t_CardCode").Specific.value.Equals(Trim("")) = True Then
                oApplication.StatusBar.SetText("Customer Id Should Not Be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If

            'If oGFun.isDuplicate(frmTransactionDoc.Items.Item("t_CardName").Specific, "[@INM_ODTD]", "CardCode", "CardCode") = False Then
            '    Return False
            'End If
            'Specfication Description
            If frmTransactionDoc.Items.Item("t_SlsOrdr").Specific.value.Equals(Trim("")) = True Then
                oApplication.StatusBar.SetText("Sales Order Number Should Not Be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If

            'Added
            'If oGFun.isDuplicate(frmTransactionDoc.Items.Item("t_Type").Specific, "[@INM_ODTD]", "Type", "Type") = False Then
            '    Return False
            'End If
            'End Added
            'Added
            If frmTransactionDoc.Items.Item("t_Type").Specific.value.Equals(Trim("")) = True Then
                oApplication.StatusBar.SetText("Customer Type Should Not Be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            'End Added
            ValidateAll = True
        Catch ex As Exception
            oApplication.StatusBar.SetText("Validate Function Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
            ValidateAll = False
        Finally
        End Try

    End Function

    Sub ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Try

            Select Case pVal.EventType
                Case SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST
                    Try
                        'Added
                        Dim oDataTable As SAPbouiCOM.DataTable
                        Dim oCFLE As SAPbouiCOM.ChooseFromListEvent = pVal
                        oDataTable = oCFLE.SelectedObjects
                        If Not oDataTable Is Nothing And frmTransactionDoc.Mode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE Then
                            Select Case pVal.ItemUID
                                Case "t_CardCode"

                                    oDBDSHeader.SetValue("U_CardCode", 0, Trim(oDataTable.GetValue("CardCode", 0)))
                                    oDBDSHeader.SetValue("U_CardName", 0, Trim(oDataTable.GetValue("CardName", 0)))
                                    'Added
                                    oDBDSHeader.SetValue("U_Type", 0, Trim(oDataTable.GetValue("CardType", 0)))

                                Case "mx_item"
                                    Select Case pVal.ColUID
                                        Case "ItemCode"
                                            oMatItem.FlushToDataSource()
                                            oDBDDetails.SetValue("U_ItemCode", pVal.Row - 1, Trim(oDataTable.GetValue("ItemCode", 0)))
                                            oDBDDetails.SetValue("U_ItemName", pVal.Row - 1, Trim(oDataTable.GetValue("ItemName", 0)))
                                            oMatItem.LoadFromDataSource()
                                            oMatItem.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                                        Case "Code"
                                            oMatItem.FlushToDataSource()
                                            oDBDDetails.SetValue("U_Code", pVal.Row - 1, Trim(oDataTable.GetValue("Code", 0)))
                                            oDBDDetails.SetValue("U_Rate", pVal.Row - 1, Trim(oDataTable.GetValue("Rate", 0)))
                                            oMatItem.LoadFromDataSource()
                                            oMatItem.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                                    End Select

                                Case "t_SlsOrdr"

                                    oDBDSHeader.SetValue("U_SlsOrdr", 0, Trim(oDataTable.GetValue("DocNum", 0)))
                                    oDBDSHeader.SetValue("U_DocEntry", 0, Trim(oDataTable.GetValue("DocEntry", 0)))

                                    ' LoadSalesOrder_Items(Trim(oDataTable.GetValue("DocEntry", 0)))
                                    LoadSalesOrdr_Delivery(Trim(oDataTable.GetValue("DocEntry", 0)))

                                    SetMatrixEditable(True)
                            End Select
                        End If
                        'End Added
                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Choose From List Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                    Finally
                    End Try
                Case SAPbouiCOM.BoEventTypes.et_LOST_FOCUS
                    Try
                        Select Case pVal.ItemUID
                            Case "mx_item"
                                Select Case pVal.ColUID
                                    Case "ItemCode"
                                        oGFun.SetNewLine(oMatItem, oDBDDetails, pVal.Row, "ItemCode")
                                End Select
                        End Select

                        'Added
                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Lost Focus Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try
                Case SAPbouiCOM.BoEventTypes.et_GOT_FOCUS
                    Try
                        Select Case pVal.ItemUID
                            Case "t_SlsOrdr"
                                sQuery = "select DocNum from ORDR where CardCode='" & oDBDSHeader.GetValue("U_CardCode", 0).Trim & "' and DocStatus='O'"
                                oGFun.ChooseFromListFilteration(frmTransactionDoc, "Num_CFL", "DocNum", sQuery)
                            Case "t_CardCode"
                                sQuery = "select CardCode from OCRD where CardType='C'"
                                oGFun.ChooseFromListFilteration(frmTransactionDoc, "CARD_CFL", "CardCode", sQuery)
                        End Select

                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Got Focus Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try

                Case (SAPbouiCOM.BoEventTypes.et_COMBO_SELECT)
                    Try
                        Select Case pVal.ItemUID
                            Case "c_series"
                                If frmTransactionDoc.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE And pVal.BeforeAction = False Then
                                    'Get the Serial Number Based On Series...
                                    Dim strSerialCode As String = frmTransactionDoc.Items.Item("c_series").Specific.Selected.Value
                                    Dim strDocNum As Long = frmTransactionDoc.BusinessObject.GetNextSerialNumber(strSerialCode, UDOID)
                                    oDBDSHeader.SetValue("DocNum", 0, strDocNum)
                                End If
                        End Select

                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Combo Select Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try
                Case SAPbouiCOM.BoEventTypes.et_CLICK
                    Try
                        Select Case pVal.ItemUID
                            Case "1"
                                If pVal.BeforeAction = True And (frmTransactionDoc.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Or frmTransactionDoc.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
                                    If Me.ValidateAll() = False Then
                                        System.Media.SystemSounds.Asterisk.Play()
                                        BubbleEvent = False
                                        Exit Sub
                                    End If
                                End If
                        End Select
                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Combo Select Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try
                Case SAPbouiCOM.BoEventTypes.et_CLICK
                    Try
                        Select Case pVal.ItemUID
                            Case "1"
                                If pVal.BeforeAction = True And (frmTransactionDoc.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Or frmTransactionDoc.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
                                    If Me.ValidateAll() = False Then
                                        System.Media.SystemSounds.Asterisk.Play()
                                        BubbleEvent = False
                                        Exit Sub
                                    End If
                                End If
                        End Select
                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Click Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try
                Case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED
                    Try
                        Select Case pVal.ItemUID
                            Case "1"
                                If pVal.ActionSuccess And frmTransactionDoc.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Then
                                    Me.InitForm()
                                End If
                                'Added End
                        End Select
                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Item Pressed Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try

                    'Validate
                Case SAPbouiCOM.BoEventTypes.et_VALIDATE
                    Try
                        If pVal.BeforeAction = False AndAlso pVal.ItemUID = "mx_item" Then
                            If pVal.ColUID = "Qty" Or pVal.ColUID = "Price" Then
                                If pVal.Row > 0 Then
                                    If oMatItem Is Nothing Then
                                        oMatItem = frmTransactionDoc.Items.Item("mx_item").Specific
                                    End If
                                    If oDBDDetails Is Nothing Then
                                        oDBDDetails = frmTransactionDoc.DataSources.DBDataSources.Item("@INM_DTD1")
                                    End If
                                    oMatItem.FlushToDataSource()
                                    Dim qtyStr As String = oDBDDetails.GetValue("U_Qty", pVal.Row - 1).Trim()
                                    Dim priceStr As String = oDBDDetails.GetValue("U_Price", pVal.Row - 1).Trim()
                                    Dim qty As Double = If(IsNumeric(qtyStr), CDbl(qtyStr), 0)
                                    Dim price As Double = If(IsNumeric(priceStr), CDbl(priceStr), 0)
                                    Dim total As Double = qty * price
                                    oDBDDetails.SetValue("U_Total", pVal.Row - 1, total.ToString("F2"))
                                    'oMatItem.LoadFromDataSource()
                                    CalculateColumnTotal()

                                    'Adding Total Tax
                                    Dim TaxAmount As Double = oDBDSHeader.GetValue("U_TaxTotal", 0)
                                    Dim TotalAmount As Double = oDBDSHeader.GetValue("U_Total", 0)
                                    TotalAmount += TaxAmount
                                    oDBDSHeader.SetValue("U_TotalAmt", 0, CDbl(TotalAmount))



                                End If
                            End If
                        End If
                        'If pVal.ColUID = "DQty" Then
                        '    'If oMatItem Is Nothing Th
                        '    '    oMatItem = frmTransactionDoc.Items.Item("mx_item").Specific
                        '    'End If
                        '    'oMatItem.LoadFromDataSource()
                        '    Dim qtyStr As String = oDBDDetails.GetValue("DocNum", pVal.Row - 1).Trim()
                        '    LoadSalesDelivery(qtyStr)
                        'End If
                        '    If pVal.ColUID = "DQty" Then
                        '        If pVal.Row > 0 Then
                        '            If oMatItem Is Nothing Then
                        '                oMatItem = frmTransactionDoc.Items.Item("mx_item").Specific
                        '            End If
                        '            If oDBDDetails Is Nothing Then
                        '                oDBDDetails = frmTransactionDoc.DataSources.DBDataSources.Item("@INM_DTD1")
                        '            End If
                        '            oMatItem.FlushToDataSource()
                        '            Dim OrdrQuantity As Double = oDBDDetails.GetValue("U_Qty", 0)
                        '            Dim DeliveredQuantity As Double = oDBDDetails.GetValue("U_DQty", 0)
                        '            Dim RemainingQuantity As Double = OrdrQuantity - DeliveredQuantity
                        '            If RemainingQuantity >= 0 Then
                        '                oDBDDetails.SetValue("U_RQty", pVal.Row - 1, RemainingQuantity.ToString("F2"))
                        '                oMatItem.LoadFromDataSource()
                        '            Else
                        '                oApplication.StatusBar.SetText("Delivered Quantity excced its Ordered Quantity :", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                        '            End If

                        '        End If
                        '    End 
                        '''''''''''''''''''''''''''''''''''''''''''''''''''''''''

                        '    If pVal.EventType = SAPbouiCOM.BoEventTypes.et_VALIDATE AndAlso pVal.BeforeAction = True Then
                        '    Select Case pVal.ItemUID
                        '        Case "SlsOrdr"   ' <-- Your Sales Order No field UID
                        '            ' Get the Sales Order value from the field
                        '            Dim SlsOrderNo As String = oForm.Items.Item("SlsOrdr").Specific.Value

                        '            ' Check if empty
                        '            If String.IsNullOrWhiteSpace(SlsOrderNo) Then
                        '                ' Show error message
                        '                oApplication.StatusBar.SetText("Please select a Sales Order before proceeding!",
                        'SAPbouiCOM.BoMessageTime.bmt_Short,
                        'SAPbouiCOM.BoStatusBarMessageType.smt_Error)

                        '                ' Prevent moving to the next field
                        '                BubbleEvent = False
                        '                Exit Sub
                        '            End If
                        '    End Select
                        'End If




                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Validate Event Failed: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try
            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText("Choose From List Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
    Sub CalculateColumnTotal()
        Try
            If oDBDDetails Is Nothing Then oDBDDetails = frmTransactionDoc.DataSources.DBDataSources.Item("@INM_DTD1")
            If oDBDSHeader Is Nothing Then oDBDSHeader = frmTransactionDoc.DataSources.DBDataSources.Item(0)

            Dim ColumnTotal As Double = 0

            For i As Integer = 1 To oMatItem.VisualRowCount

                Dim lineTotal As Double = CDbl(oMatItem.Columns.Item("Total").Cells.Item(i).Specific.value)

                ColumnTotal += lineTotal

            Next
            oDBDSHeader.SetValue("U_Total", 0, CDbl(ColumnTotal))

        Catch ex As Exception
            oApplication.StatusBar.SetText("Error calculating grand total: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try

        'Adding Tax
        '    Try
        '        If oDBDDetails Is Nothing Then oDBDDetails = frmTransactionDoc.DataSources.DBDataSources.Item("@INM_DTD1")
        '        If oDBDSHeader Is Nothing Then oDBDSHeader = frmTransactionDoc.DataSources.DBDataSources.Item(0)

        '        Dim TaxTotal As Double = 0

        '        For i As Integer = 1 To oMatItem.VisualRowCount

        '            Dim LineTotal As Double = oMatItem.Columns.Item("Total").Cells.Item(i).Specific.value
        '            Dim TaxRate As String = oMatItem.Columns.Item("Rate").Cells.Item(i).Specific.value


        '            Dim TotalTax = (LineTotal * TaxRate) / 100

        '            TaxTotal += TotalTax

        '        Next
        '        oDBDSHeader.SetValue("U_TaxTotal", 0, CDbl(TaxTotal))

        '    Catch ex As Exception
        '        oApplication.StatusBar.SetText("Error calculating Tax Total: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        '    End Try
    End Sub

    Sub MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Try
            Select Case pVal.MenuUID
                Case "1282"
                    Me.InitForm()
                Case "1281"
                    frmTransactionDoc.ActiveItem = "t_DocNum"
            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText("Menu Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub

    Sub FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByRef BubbleEvent As Boolean)
        Try
            Select Case BusinessObjectInfo.EventType
                Case SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD, SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE
                    If BusinessObjectInfo.BeforeAction = True Then
                        If Me.ValidateAll() = False Then
                            System.Media.SystemSounds.Asterisk.Play()
                            BubbleEvent = False
                            Exit Sub
                        End If
                        If frmTransactionDoc.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Then

                            oDBDSHeader.SetValue("DocNum", 0, oGFun.GetCodeGeneration("[@INM_ODTD]"))

                        End If
                    End If
                Case SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD
                    If BusinessObjectInfo.ActionSuccess = True Then
                        oApplication.Menus.Item("1283").Enabled = False


                        'If oGFun.FormAccessRights_SecondLevel(UDOID) Then
                        '    frmSpecificationMaster.Mode = SAPbouiCOM.BoFormMode.fm_VIEW_MODE
                        'End If
                    End If
            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText("Form Data Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub

End Class






'Sub LoadSalesOrdr_Delivery(Document As Integer)
'    Try
'        Dim Str As String = "Exec GetSalesOrder '& Document &'"
'        Dim Rset As SAPbobsCOM.Recordset = oGFun.DoQuery(Str)
'        If Rset.RecordCount > 0 Then
'            Rset.MoveFirst()
'            oMatItem.FlushToDataSource()
'            For i As Integer = 1 To Rset.RecordCount
'                oDBDDetails.InsertRecord(oDBDDetails.Size)
'                oDBDDetails.Offset = oDBDDetails.Size - 1
'                oDBDDetails.SetValue("LineID", oDBDDetails.Offset, oDBDDetails.Size)
'                oDBDDetails.SetValue("U_ItemCode", oDBDDetails.Offset, Rset.Fields.Item("ItemCode").Value)
'                oDBDDetails.SetValue("U_ItemName", oDBDDetails.Offset, Rset.Fields.Item("Dscription").Value)
'                oDBDDetails.SetValue("U_Qty", oDBDDetails.Offset, Rset.Fields.Item("Quantity").Value)
'                oDBDDetails.SetValue("U_Price", oDBDDetails.Offset, Rset.Fields.Item("Price").Value)
'                oDBDDetails.SetValue("U_Code", oDBDDetails.Offset, Rset.Fields.Item("TaxCode").Value)
'                'oDBDDetails.SetValue("U_Rate", oDBDDetails.Offset, Rset.Fields.Item("Rate").Value)
'                oDBDDetails.SetValue("U_Total", oDBDDetails.Offset, Rset.Fields.Item("LineTotal").Value)

'                Rset.MoveNext()
'            Next
'            oMatItem.LoadFromDataSource()
'        End If

'    Catch ex As Exception
'        oApplication.StatusBar.SetText("LoadSalesOrder_Delivery Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
'    Finally
'    End Try


'End Sub
