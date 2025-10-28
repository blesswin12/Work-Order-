''' <summary>
''' GGlobally whatever variable do you want declare here 
''' We can use any class and module from here  
''' </summary>
''' <remarks></remarks>
Module GolabalVariables1
#Region " ... Common For SAP ..."
    Public oCompany As SAPbobsCOM.Company
    Public oGFun As New GlobalFunctions
    Public oForm As SAPbouiCOM.Form

#End Region

#Region " ... Common For Forms ..."


    'Specification Master
    Public SpecficationMasterFormID As String = "SPM"
    Public SpecficationMasterXML As String = "SpecificationMaster.xml"
    Public oSpecficationMaster As New SpecificationMaster

    'Assign Master
    Public AssignMasterFormID As String = "ASM"
    Public AssignMasterXML As String = "AssignMaster.xml"
    Public oAssignMaster As New AssignMaster

    'Demo Transaction Document
    Public TransactionDocFormID As String = "DTD"
    Public TransactionDocXML As String = "TransactionDoc.xml"
    Public oTransactionDoc As New TransactionDoc


    'Work Order 
    Public WorkOrderFormID As String = "WOR"
    Public WorkOrderXML As String = "WorkOrder.xml"
    Public oWorkOrder As New WorkOrder


#End Region


#Region " ... Gentral Purpose ..."
    Public v_RetVal, v_ErrCode As Long
    Public v_ErrMsg As String = ""
    Public ErrCode As Long
    Public ErrMsg As String = ""
    Public addonName As String = "Sample Addon"
    'Attachment Option
    Public ShowFolderBrowserThread As Threading.Thread
    Public BankFileName As String
    Public boolModelForm As Boolean = False
    Public boolModelFormID As String = ""
    Public ShouldNotErrorMsg As String = " Should Not be Left Empty"
    ' Variables ..
    Public sQuery As String = ""
#End Region

End Module
