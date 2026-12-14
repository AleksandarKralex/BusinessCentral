namespace Kralex.Documents;

using Microsoft.Sales.History;

pageextension 50101 "KRX Posted Sales Shipments" extends "Posted Sales Shipments"
{
    actions
    {
        addafter("&Print")
        {
            action(KRXPrintDeliveryNote)
            {
                ApplicationArea = Basic, Suite;
                Caption = 'Delivery Note (Kralex)';
                Image = Print;
                ToolTip = 'Print the Kralex delivery note for the selected shipments.';

                trigger OnAction()
                var
                    SalesShptHeader: Record "Sales Shipment Header";
                begin
                    CurrPage.SetSelectionFilter(SalesShptHeader);
                    Report.RunModal(Report::"KRX Delivery Note", true, false, SalesShptHeader);
                end;
            }
            action(KRXPrintDeclConformity)
            {
                ApplicationArea = Basic, Suite;
                Caption = 'Declaration of Conformity (Kralex)';
                Image = Certificate;
                ToolTip = 'Print the declaration of conformity for the selected shipments.';

                trigger OnAction()
                var
                    SalesShptHeader: Record "Sales Shipment Header";
                begin
                    CurrPage.SetSelectionFilter(SalesShptHeader);
                    Report.RunModal(Report::"KRX Declaration of Conformity", true, false, SalesShptHeader);
                end;
            }
        }
        addafter("&Print_Promoted")
        {
            actionref(KRXPrintDeliveryNote_Promoted; KRXPrintDeliveryNote) { }
            actionref(KRXPrintDeclConformity_Promoted; KRXPrintDeclConformity) { }
        }
    }
}
