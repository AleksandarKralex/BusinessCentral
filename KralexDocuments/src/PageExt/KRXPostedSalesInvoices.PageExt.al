namespace Kralex.Documents;

using Microsoft.Sales.History;

pageextension 50103 "KRX Posted Sales Invoices" extends "Posted Sales Invoices"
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
                ToolTip = 'Print the Kralex invoice layout for the selected invoices.';

                trigger OnAction()
                var
                    SalesInvHeader: Record "Sales Invoice Header";
                begin
                    CurrPage.SetSelectionFilter(SalesInvHeader);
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
