namespace Kralex.Documents;

using Microsoft.Sales.History;

pageextension 50100 "KRX Posted Sales Shipment" extends "Posted Sales Shipment"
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
                ToolTip = 'Print the Kralex delivery note for this shipment.';

                trigger OnAction()
                var
                    SalesShptHeader: Record "Sales Shipment Header";
                begin
                    SalesShptHeader := Rec;
                    SalesShptHeader.SetRecFilter();
                    Report.RunModal(Report::"KRX Delivery Note", true, false, SalesShptHeader);
                end;
            }
            action(KRXPrintDeclConformity)
            {
                ApplicationArea = Basic, Suite;
                Caption = 'Declaration of Conformity (Kralex)';
                Image = Certificate;
                ToolTip = 'Print the declaration of conformity for the products in this shipment.';

                trigger OnAction()
                var
                    SalesShptHeader: Record "Sales Shipment Header";
                begin
                    SalesShptHeader := Rec;
                    SalesShptHeader.SetRecFilter();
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
