
'' <summary>
'' SAP has set of different events For access the controls.
'' In this module particularly using to control events.
'' 1) Menu Event using for while the User choose the menus to select the patricular form 
'' 2) Item Event using for to pass the event Function while user doing process
'' 3) Form Data Event Using to Insert,Update,Delete data on Date Base 
'' 4) Status Bar Event will be call when display message to user, message may be will come 
''    Warring or Error
'' </summary>
'' <remarks></remarks>

Module EventHandler

#Region " ... Common Variables For SAP ..."
    Public WithEvents oApplication As SAPbouiCOM.Application
#End Region

#Region " ... 1) Menu Event ..."
    Private Sub oApplication_MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean) Handles oApplication.MenuEvent
        Try
            If pVal.BeforeAction = False Then
                Select Case pVal.MenuUID


                        'Specification Master
                    Case SpecficationMasterFormID

                        If oGFun.FormExist(SpecficationMasterFormID) Then
                            oApplication.Forms.Item(SpecficationMasterFormID).Visible = True
                            oApplication.Forms.Item(SpecficationMasterFormID).Select()
                        Else
                            oSpecficationMaster.LoadSpecificationMaster()
                        End If

                                 'Assign Master
                    Case AssignMasterFormID

                        If oGFun.FormExist(AssignMasterFormID) Then
                            oApplication.Forms.Item(AssignMasterFormID).Visible = True
                            oApplication.Forms.Item(AssignMasterFormID).Select()
                        Else
                            oAssignMaster.LoadAssignMaster()
                        End If

                         'Demo Transaction Document
                    Case TransactionDocFormID

                        If oGFun.FormExist(TransactionDocFormID) Then
                            oApplication.Forms.Item(TransactionDocFormID).Visible = True
                            oApplication.Forms.Item(TransactionDocFormID).Select()
                        Else
                            oTransactionDoc.LoadTransactionDoc()
                        End If

                         'Work Order
                    Case WorkOrderFormID

                        If oGFun.FormExist(WorkOrderFormID) Then
                            oApplication.Forms.Item(WorkOrderFormID).Visible = True
                            oApplication.Forms.Item(WorkOrderFormID).Select()
                        Else
                            oWorkOrder.LoadWorkOrder()
                        End If



                End Select
                oForm = oApplication.Forms.ActiveForm
                Select Case pVal.MenuUID
                    Case "1282", "1281", "1292", "1293", "1287", "519", "1284", "1286"
                        Select Case oForm.UniqueID



                            Case SpecficationMasterFormID                      'Specification Master
                                oSpecficationMaster.MenuEvent(pVal, BubbleEvent)

                            Case AssignMasterFormID                      'Assign Master
                                oAssignMaster.MenuEvent(pVal, BubbleEvent)

                            Case TransactionDocFormID                      'Demo Transaction Document
                                oTransactionDoc.MenuEvent(pVal, BubbleEvent)

                            Case WorkOrderFormID                      'WorkOrder Document
                                oWorkOrder.MenuEvent(pVal, BubbleEvent)



                        End Select
                End Select
                Select Case oForm.Type


                End Select
                Select Case oForm.TypeEx





                End Select

                If pVal.MenuUID = "526" Then
                    oCompany.Disconnect()
                    oApplication.StatusBar.SetText("BulkInvoicePosting AddOn is DisConnected . . .", SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Success)
                    End
                End If
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText("BulkInvoicePosting Menu Event Failed : " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
#End Region

    Private Sub oApplication_AppEvent(ByVal EventType As SAPbouiCOM.BoAppEventTypes) Handles oApplication.AppEvent
        Try
            Select Case EventType
                Case SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged, SAPbouiCOM.BoAppEventTypes.aet_LanguageChanged, SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition, SAPbouiCOM.BoAppEventTypes.aet_ShutDown
                    System.Windows.Forms.Application.Exit()
            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText("Application Event Failed: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try

    End Sub

#Region " ... 2) Item Event ..."
    Private Sub oApplication_ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean) Handles oApplication.ItemEvent
        Try
            Select Case pVal.FormUID

                Case SpecficationMasterFormID
                    oSpecficationMaster.ItemEvent(FormUID, pVal, BubbleEvent)

                Case AssignMasterFormID
                    oAssignMaster.ItemEvent(FormUID, pVal, BubbleEvent)

                Case TransactionDocFormID
                    oTransactionDoc.ItemEvent(FormUID, pVal, BubbleEvent)

                Case WorkOrderFormID
                    oWorkOrder.ItemEvent(FormUID, pVal, BubbleEvent)

            End Select
            Select Case pVal.FormTypeEx

            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText("Production  ItemEvent Failed : " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
#End Region

#Region " ... 3) FormDataEvent ..."
    Private Sub oApplication_FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByRef BubbleEvent As Boolean) Handles oApplication.FormDataEvent
        Try
            Select Case BusinessObjectInfo.FormUID

                Case SpecficationMasterFormID
                    oSpecficationMaster.FormDataEvent(BusinessObjectInfo, BubbleEvent)

                Case AssignMasterFormID
                    oAssignMaster.FormDataEvent(BusinessObjectInfo, BubbleEvent)

                Case TransactionDocFormID
                    oTransactionDoc.FormDataEvent(BusinessObjectInfo, BubbleEvent)

                Case WorkOrderFormID
                    oWorkOrder.FormDataEvent(BusinessObjectInfo, BubbleEvent)





            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText("Production FormDataEvent Failed : " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
#End Region

#Region " ... 4) Status Bar Event ..."
    Public Sub oApplication_StatusBarEvent(ByVal Text As String, ByVal MessageType As SAPbouiCOM.BoStatusBarMessageType) Handles oApplication.StatusBarEvent
        Try
            If MessageType = SAPbouiCOM.BoStatusBarMessageType.smt_Warning Or MessageType = SAPbouiCOM.BoStatusBarMessageType.smt_Error Then
                System.Media.SystemSounds.Asterisk.Play()
            End If
        Catch ex As Exception
            oApplication.StatusBar.SetText("Production StatusBarEvent Event Failed : " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
#End Region

#Region " ... 5) Set Event Filter ..."
    Public Sub SetEventFilter()
        Try
        Catch ex As Exception
            oApplication.StatusBar.SetText(ex.Message)
        Finally
        End Try
    End Sub
#End Region

#Region " ... 6) Right Click Event ..."
    Private Sub oApplication_RightClickEvent(ByRef eventInfo As SAPbouiCOM.ContextMenuInfo, ByRef BubbleEvent As Boolean) Handles oApplication.RightClickEvent
        Try
            'Delete the User Creation Menus from Main Menu ..


            Select Case eventInfo.FormUID



            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText(addonName & " : Right Click Event Failed : " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub
#End Region

#Region " ... 7) LayoutKeyEvent  ..."

    Private Sub oApplication_LayoutKeyEvent(ByRef eventInfo As SAPbouiCOM.LayoutKeyInfo, ByRef BubbleEvent As Boolean) Handles oApplication.LayoutKeyEvent
        Try
            Select Case eventInfo.FormUID


            End Select
        Catch ex As Exception
            oApplication.StatusBar.SetText(addonName & " : LayoutKeyEvent Failed : " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning)
        Finally
        End Try
    End Sub

#End Region
End Module