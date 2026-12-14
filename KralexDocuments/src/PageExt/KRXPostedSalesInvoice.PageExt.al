namespace Kralex.Documents;

using Microsoft.Sales.History;

pageextension 50102 "KRX Posted Sales Invoice" extends "Posted Sales Invoice"
{
    actions
    {
        addafter(Print)
        {
            action(KRXPrintInvoice)
            {
                ApplicationArea = Basic, Suite;
                Caption = 'Invoice (Kralex)';
                Image = Print;
                ToolTip = 'Print the Kralex invoice layout for this invoice.';

                trigger OnAction()
                var
                    SalesInvHeader: Record "Sales Invoice Header";
                begin
                    SalesInvHeader := Rec;
                    SalesInvHeader.SetRecFilter();
                    Report.RunModal(Report::"KRX Sales Invoice", true, false, SalesInvHeader);
                end;
            }
        }
        addafter(Print_Promoted)
        {
            actionref(KRXPrintInvoice_Promoted; KRXPrintInvoice) { }
        }
    }
}
