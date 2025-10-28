Public Class WorkOrder
    Dim frmWorkOrder As SAPbouiCOM.Form
    Dim oDBDSHeader, oDBDDetails, oDBDDetails1 As SAPbouiCOM.DBDataSource
    Dim oMatItem, oMatItem1 As SAPbouiCOM.Matrix
    Dim Bool As Boolean = False
    Dim UDOID As String = "WOR"

    Sub LoadWorkOrder()
        Try
            oGFun.LoadXML(frmWorkOrder, WorkOrderFormID, WorkOrderXML)
            frmWorkOrder = oApplication.Forms.Item(WorkOrderFormID)
            oDBDSHeader = frmWorkOrder.DataSources.DBDataSources.Item("@INM_OWOR")
            oDBDDetails = frmWorkOrder.DataSources.DBDataSources.Item("@INM_WOR1")
            oDBDDetails1 = frmWorkOrder.DataSources.DBDataSources.Item("@INM_WOR2")
            oMatItem = frmWorkOrder.Items.Item("mx_item").Specific
            oMatItem1 = frmWorkOrder.Items.Item("mx_item1").Specific
            Me.DefineModesForFields()
            Me.InitForm()
        Catch ex As Exception
            oGFun.StatusBarErrorMsg("Load -- Demo Transaction Doc -- Failed : " & ex.Message)
        Finally
        End Try
    End Sub

    Sub InitForm()
        Try
            frmWorkOrder.Freeze(True)
            oGFun.LoadDocumentDate(frmWorkOrder.Items.Item("t_Date").Specific) ' Load Document Date
            oGFun.LoadComboBoxSeries(frmWorkOrder.Items.Item("c_series").Specific, UDOID) ' Load the Combo Box Series)

            oGFun.SetNewLine(oMatItem, oDBDDetails)
            oGFun.SetNewLine(oMatItem1, oDBDDetails1)
            frmWorkOrder.ActiveItem = "t_ItmCode"
            ' SetMatrixEditable(False)


            'CalculatePlannedQuantity()
            frmWorkOrder.Freeze(False)
        Catch ex As Exception
            oApplication.StatusBar.SetText("InitForm Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
            frmWorkOrder.Freeze(False)
        Finally
        End Try
    End Sub

    Sub DefineModesForFields()
        Try
            frmWorkOrder.Items.Item("t_ItmCode").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
        Catch ex As Exception
            oApplication.StatusBar.SetText("DefineModesForFields Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
    Sub LoadSalesOrder_Items(SalesOrdeerEntry As String)
        Try
            'Dim Str As String = "Select B.ItemCode,B.Dscription,B.Quantity,B.Price,B.TaxCode,C.Rate,B.LineTotal from ORDR A,RDR1 B,OSTA C Where A.DocEntry=B.DocEntry and A.DocEntry='" & SalesOrdeerEntry & "' and B.TaxCode=C.Code"
            Dim Str As String = "Exec GetSalesOrder'" & SalesOrdeerEntry & "'"

            Dim Rset As SAPbobsCOM.Recordset = oGFun.DoQuery(Str)
            oMatItem1.Clear()
            oDBDDetails1.Clear()
            If Rset.RecordCount > 0 Then
                Rset.MoveFirst()
                For i As Integer = 1 To Rset.RecordCount
                    oDBDDetails1.InsertRecord(oDBDDetails1.Size)
                    oDBDDetails1.Offset = oDBDDetails1.Size - 1
                    oDBDDetails1.SetValue("LineID", oDBDDetails1.Offset, oDBDDetails1.Size)
                    oDBDDetails1.SetValue("U_CardCode", oDBDDetails1.Offset, Rset.Fields.Item("CardCode").Value)
                    oDBDDetails1.SetValue("U_CardName", oDBDDetails1.Offset, Rset.Fields.Item("CardName").Value)
                    'oDBDDetails1.SetValue("U_DocDate", oDBDDetails1.Offset, Rset.Fields.Item("DocDate").Value)
                    oDBDDetails1.SetValue("U_ItemCode", oDBDDetails1.Offset, Rset.Fields.Item("ItemCode").Value)
                    oDBDDetails1.SetValue("U_ItemName", oDBDDetails1.Offset, Rset.Fields.Item("Dscription").Value)
                    oDBDDetails1.SetValue("U_Qty", oDBDDetails1.Offset, Rset.Fields.Item("Quantity").Value)
                    oDBDDetails1.SetValue("U_Price", oDBDDetails1.Offset, Rset.Fields.Item("Price").Value)
                    oDBDDetails1.SetValue("U_Total", oDBDDetails1.Offset, Rset.Fields.Item("LineTotal").Value)

                    Rset.MoveNext()
                Next
                oMatItem1.LoadFromDataSource()
                CalculateColumnTotal()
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
                    oDBDDetails.SetValue("U_CardCode", oDBDDetails.Offset, Rset.Fields.Item("CardCode").Value)
                    oDBDDetails.SetValue("U_CardName", oDBDDetails.Offset, Rset.Fields.Item("CardName").Value)
                    oDBDDetails.SetValue("U_Date1", oDBDDetails.Offset, Rset.Fields.Item("DocDate").Value)
                    oDBDDetails.SetValue("U_ItemCode", oDBDDetails.Offset, Rset.Fields.Item("ItemCode").Value)
                    oDBDDetails.SetValue("U_ItemName", oDBDDetails.Offset, Rset.Fields.Item("Dscription").Value)
                    oDBDDetails.SetValue("U_Qty", oDBDDetails.Offset, Rset.Fields.Item("Quantity").Value)

                    'oDBDDetails.SetValue("U_RQty", oDBDDetails.Offset, Rset.Fields.Item("BalanceQty").Value)
                    'oDBDDetails.SetValue("U_DQty", oDBDDetails.Offset, Rset.Fields.Item("BalanceQty").Value)
                    oDBDDetails.SetValue("U_Price", oDBDDetails.Offset, Rset.Fields.Item("Price").Value)
                    'oDBDDetails.SetValue("U_Code", oDBDDetails.Offset, Rset.Fields.Item("TaxCode").Value)
                    'oDBDDetails.SetValue("U_Rate", oDBDDetails.Offset, Rset.Fields.Item("Rate").Value)
                    oDBDDetails.SetValue("U_Total", oDBDDetails.Offset, Rset.Fields.Item("LineTotal").Value)

                    Rset.MoveNext()
                Next
                oMatItem.LoadFromDataSource()




            End If


        Catch ex As Exception
            oApplication.StatusBar.SetText("LoadSalesOrder_Delivery Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
    Sub LoadGetBOM(Document As String)
        Try

            Dim Str1 As String = "Exec sp_GetBOM '" & Document & "'"
            Dim Rset As SAPbobsCOM.Recordset = oGFun.DoQuery(Str1)
            oMatItem.Clear()
            oDBDDetails.Clear()
            If Rset.RecordCount > 0 Then
                Rset.MoveFirst()

                For i As Integer = 1 To Rset.RecordCount
                    oDBDDetails.InsertRecord(oDBDDetails.Size)
                    oDBDDetails.Offset = oDBDDetails.Size - 1
                    oDBDDetails.SetValue("LineID", oDBDDetails.Offset, oDBDDetails.Size)
                    oDBDDetails.SetValue("U_Parent", oDBDDetails.Offset, Rset.Fields.Item("ParentItem").Value)
                    oDBDDetails.SetValue("U_ItemCode", oDBDDetails.Offset, Rset.Fields.Item("ItemCode").Value)
                    oDBDDetails.SetValue("U_ItemName", oDBDDetails.Offset, Rset.Fields.Item("ItemName").Value)
                    oDBDDetails.SetValue("U_Qty", oDBDDetails.Offset, Rset.Fields.Item("Quantity").Value)
                    oDBDDetails.SetValue("U_Level", oDBDDetails.Offset, Rset.Fields.Item("Level").Value)
                    Rset.MoveNext()
                Next
                oMatItem.LoadFromDataSource()
                ' CalculatePlannedQuantity()
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText("LoadGetBom Method Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub

    'Sub SetMatrixEditable(isEditable As Boolean)
    '    Try
    '        For i As Integer = 1 To oMatItem.Columns.Count
    '            If oMatItem.Columns.Item(i) IsNot Nothing Then
    '                oMatItem.Columns.Item(i).Editable = isEditable
    '            End If
    '        Next
    '    Catch ex As Exception
    '        oApplication.StatusBar.SetText("SetMatrixEditable Failed: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None)
    '    End Try
    'End Sub

    Function ValidateAll() As Boolean
        Try

            'Specification No
            If frmWorkOrder.Items.Item("t_ItmCode").Specific.value.Equals(Trim("")) = True Then
                oApplication.StatusBar.SetText("Item Code Should Not Be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If

            'If oGFun.isDuplicate(frmTransactionDoc.Items.Item("t_CardName").Specific, "[@INM_ODTD]", "CardCode", "CardCode") = False Then
            '    Return False
            'End If
            'Specfication Description

            If frmWorkOrder.Items.Item("t_SlsOrdr").Specific.value.Equals(Trim("")) = True Then
                oApplication.StatusBar.SetText("Sales Order Number Should Not Be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If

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
                        If Not oDataTable Is Nothing And frmWorkOrder.Mode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE Then
                            Select Case pVal.ItemUID
                                Case "t_ItmCode"

                                    oDBDSHeader.SetValue("U_ItmCode", 0, Trim(oDataTable.GetValue("Code", 0)))
                                    oDBDSHeader.SetValue("U_ItmName", 0, Trim(oDataTable.GetValue("Name", 0)))
                                    LoadGetBOM(Trim(oDataTable.GetValue("Code", 0)))
                                'Case "mx_item"
                                '    Select Case pVal.ColUID
                                '        Case "ItemCode"
                                '            oMatItem.FlushToDataSource()
                                '            oDBDDetails.SetValue("U_ItemCode", pVal.Row - 1, Trim(oDataTable.GetValue("ItemCode", 0)))
                                '            oDBDDetails.SetValue("U_ItemName", pVal.Row - 1, Trim(oDataTable.GetValue("ItemName", 0)))
                                '            oMatItem.LoadFromDataSource()
                                '            oMatItem.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                                '        Case "Code"
                                '            oMatItem.FlushToDataSource()
                                '            oDBDDetails.SetValue("U_Code", pVal.Row - 1, Trim(oDataTable.GetValue("Code", 0)))
                                '            oDBDDetails.SetValue("U_Rate", pVal.Row - 1, Trim(oDataTable.GetValue("Rate", 0)))
                                '            oMatItem.LoadFromDataSource()
                                '            oMatItem.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                                '    End Select

                                Case "t_SlsOrdr"

                                    oDBDSHeader.SetValue("U_SlsOrdr", 0, Trim(oDataTable.GetValue("DocNum", 0)))
                                    oDBDSHeader.SetValue("U_DocEntry", 0, Trim(oDataTable.GetValue("DocEntry", 0)))

                                    LoadSalesOrder_Items(Trim(oDataTable.GetValue("DocEntry", 0)))
                                    'LoadSalesOrdr_Delivery(Trim(oDataTable.GetValue("DocEntry", 0)))

                                    ' SetMatrixEditable(True)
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
                                sQuery = "Exec ChooseSalesOrder '" & oDBDSHeader.GetValue("U_ItmCode", 0).Trim & "'"
                                oGFun.ChooseFromListFilteration(frmWorkOrder, "Num_CFL", "DocNum", sQuery)
                            Case "t_ItmCode"
                                sQuery = "select Code from OITT where ItmCode='" & oDBDSHeader.GetValue("U_ItmCode", 0).Trim & "' "
                                oGFun.ChooseFromListFilteration(frmWorkOrder, "CARD_CFL", "U_ItmCode", sQuery)
                        End Select

                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Got Focus Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try

                Case (SAPbouiCOM.BoEventTypes.et_COMBO_SELECT)
                    Try
                        Select Case pVal.ItemUID
                            Case "c_series"
                                If frmWorkOrder.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE And pVal.BeforeAction = False Then
                                    'Get the Serial Number Based On Series...
                                    Dim strSerialCode As String = frmWorkOrder.Items.Item("c_series").Specific.Selected.Value
                                    Dim strDocNum As Long = frmWorkOrder.BusinessObject.GetNextSerialNumber(strSerialCode, UDOID)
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
                                If pVal.BeforeAction = True And (frmWorkOrder.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Or frmWorkOrder.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
                                    If Me.ValidateAll() = False Then
                                        System.Media.SystemSounds.Asterisk.Play()
                                        BubbleEvent = False
                                        Exit Sub
                                    End If
                                End If
                                'Case "tab_Content" : oForm.PaneLevel = 1
                        End Select
                    Catch ex As Exception
                        oApplication.StatusBar.SetText("Combo Select Event Failed:" & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
                    Finally
                    End Try
                Case SAPbouiCOM.BoEventTypes.et_CLICK
                    Try
                        Select Case pVal.ItemUID
                            Case "1"
                                If pVal.BeforeAction = True And (frmWorkOrder.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Or frmWorkOrder.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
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
                                If pVal.ActionSuccess And frmWorkOrder.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Then
                                    Me.InitForm()
                                End If
                            Case "ItmDtls"
                                If pVal.BeforeAction = False Then
                                    frmWorkOrder.Freeze(True)
                                    frmWorkOrder.PaneLevel = 1
                                    frmWorkOrder.Settings.MatrixUID = "mx_item"
                                    frmWorkOrder.Freeze(False)
                                End If
                            Case "OrdrDtls"
                                If pVal.BeforeAction = False Then
                                    frmWorkOrder.Freeze(True)
                                    frmWorkOrder.PaneLevel = 2
                                    frmWorkOrder.Settings.MatrixUID = "mx_item1"
                                    frmWorkOrder.Freeze(False)
                                End If
                            Case "Note"
                                If pVal.BeforeAction = False Then
                                    frmWorkOrder.Freeze(True)
                                    frmWorkOrder.PaneLevel = 3
                                    frmWorkOrder.Freeze(False)
                                End If
                            Case "t_ItmCode"
                                If pVal.BeforeAction = False Then
                                    oForm.PaneLevel = 1
                                End If
                            Case "t_SlsOrdr"
                                If pVal.BeforeAction = False Then
                                    oForm.PaneLevel = 2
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
                        If pVal.BeforeAction = False Then
                            Select Case pVal.ItemUID
                                Case "t_OQty"
                                    CalculatePlannedQuantity()
                            End Select

                        End If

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
            If oDBDDetails1 Is Nothing Then oDBDDetails1 = frmWorkOrder.DataSources.DBDataSources.Item("@INM_WOR2")
            If oDBDSHeader Is Nothing Then oDBDSHeader = frmWorkOrder.DataSources.DBDataSources.Item(0)

            Dim ColumnTotal As Double = 0

            For i As Integer = 1 To oMatItem1.VisualRowCount

                Dim lineTotal As Double = CDbl(oMatItem1.Columns.Item("Total").Cells.Item(i).Specific.value)

                ColumnTotal += lineTotal

            Next
            oDBDSHeader.SetValue("U_TotalAmt", 0, CDbl(ColumnTotal))

        Catch ex As Exception
            oApplication.StatusBar.SetText("Error calculating grand total: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try


    End Sub
    Sub CalculatePlannedQuantity()
        Try
            ' Ensure DataSources are ready
            If oDBDDetails Is Nothing Then oDBDDetails = frmWorkOrder.DataSources.DBDataSources.Item("@INM_WOR1")
            If oDBDSHeader Is Nothing Then oDBDSHeader = frmWorkOrder.DataSources.DBDataSources.Item("@INM_OWOR")

            frmWorkOrder.Freeze(True)
            oMatItem.FlushToDataSource()

            ' --- Step 1: Get Order Quantity from header ---
            Dim OrdrStr As String = oDBDSHeader.GetValue("U_OQty", 0).Trim()
            Dim OrdrQty As Double = 0
            If IsNumeric(OrdrStr) Then OrdrQty = CDbl(OrdrStr)

            ' --- Step 2: Initialize dictionary to store parent planned qty ---
            Dim PlannedDict As New System.Collections.Generic.Dictionary(Of String, Double)()

            ' --- Step 3: Loop through BOM rows ---
            For i As Integer = 1 To oMatItem.VisualRowCount
                Dim Parent As String = oDBDDetails.GetValue("U_Parent", i - 1).Trim()
                Dim ItemCode As String = oDBDDetails.GetValue("U_ItemCode", i - 1).Trim()
                Dim QtyStr As String = oDBDDetails.GetValue("U_Qty", i - 1).Trim()

                Dim BaseQty As Double = 0
                If IsNumeric(QtyStr) Then BaseQty = CDbl(QtyStr)

                Dim PlannedQty As Double = 0

                ' --- Step 4: Calculation logic ---
                If Parent = "" Or Parent = "-" Then
                    ' Top-level (FG)
                    PlannedQty = OrdrQty * BaseQty
                ElseIf PlannedDict.ContainsKey(Parent) Then
                    ' Child item (SFG or RM)
                    PlannedQty = PlannedDict(Parent) * BaseQty
                Else
                    ' Parent not yet found (fallback)
                    PlannedQty = OrdrQty * BaseQty
                End If

                ' --- Step 5: Store result ---
                If PlannedDict.ContainsKey(ItemCode) Then
                    PlannedDict(ItemCode) = PlannedQty
                Else
                    PlannedDict.Add(ItemCode, PlannedQty)
                End If

                ' --- Step 6: Update DB DataSource ---
                oDBDDetails.SetValue("U_PQty", i - 1, PlannedQty.ToString("F2"))
            Next

            ' --- Step 7: Reload data into matrix ---
            oMatItem.LoadFromDataSource()
            frmWorkOrder.Freeze(False)

        Catch ex As Exception
            frmWorkOrder.Freeze(False)
            oApplication.StatusBar.SetText("Error in CalculatePlannedQuantity: " & ex.Message,
                                       SAPbouiCOM.BoMessageTime.bmt_Short,
                                       SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try

    End Sub


    Sub MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Try
            Select Case pVal.MenuUID
                Case "1282"
                    Me.InitForm()
                Case "1281"
                    frmWorkOrder.ActiveItem = "t_DocNum"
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
                        If frmWorkOrder.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Then

                            oDBDSHeader.SetValue("DocNum", 0, oGFun.GetCodeGeneration("[@INM_OWOR]"))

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
