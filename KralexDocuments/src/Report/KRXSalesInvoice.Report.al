namespace Kralex.Documents;

using Microsoft.Bank.BankAccount;
using Microsoft.Finance.GeneralLedger.Setup;
using Microsoft.Finance.VAT.Calculation;
using Microsoft.Foundation.Address;
using Microsoft.Foundation.Company;
using Microsoft.Foundation.PaymentTerms;
using Microsoft.Foundation.Shipping;
using Microsoft.Sales.History;
using System.Globalization;
using System.Text;

/// <summary>
/// Sales invoice printed from a posted sales invoice, with VAT specification.
/// All fixed texts are labels, translated through XLIFF.
/// </summary>
report 50101 "KRX Sales Invoice"
{
    Caption = 'Sales Invoice (Kralex)';
    ApplicationArea = Basic, Suite;
    UsageCategory = ReportsAndAnalysis;
    DefaultRenderingLayout = KRXSalesInvoiceWord;
    WordMergeDataItem = Header;
    PreviewMode = PrintLayout;

    dataset
    {
        dataitem(Header; "Sales Invoice Header")
        {
            DataItemTableView = sorting("No.");
            RequestFilterFields = "No.", "Sell-to Customer No.", "Posting Date";
            RequestFilterHeading = 'Posted Sales Invoice';

            column(DocumentNo; "No.") { }
            column(PostingDate; Format("Posting Date")) { }
            column(DueDate; Format("Due Date")) { }
            column(ShipmentDate; Format("Shipment Date")) { }
            column(OrderNo; "Order No.") { }
            column(ExternalDocumentNo; "External Document No.") { }
            column(YourReference; "Your Reference") { }
            column(CustomerNo; "Bill-to Customer No.") { }
            column(CustomerVATRegNo; "VAT Registration No.") { }
            column(CurrencyCode; CurrencyCode) { }
            column(PaymentTermsDescription; PaymentTermsDescription) { }
            column(PaymentMethodDescription; PaymentMethodDescription) { }
            column(ShipmentMethodDescription; ShipmentMethodDescription) { }
            column(TotalAmountExclVAT; FormatAmount(Amount)) { }
            column(TotalVATAmount; FormatAmount("Amount Including VAT" - Amount)) { }
            column(TotalAmountInclVAT; FormatAmount("Amount Including VAT")) { }
            column(CompanyName; CompanyInfo.Name) { }
            column(CompanyAddress1; CompanyAddr[1]) { }
            column(CompanyAddress2; CompanyAddr[2]) { }
            column(CompanyAddress3; CompanyAddr[3]) { }
            column(CompanyAddress4; CompanyAddr[4]) { }
            column(CompanyAddress5; CompanyAddr[5]) { }
            column(CompanyAddress6; CompanyAddr[6]) { }
            column(CompanyVATRegNo; CompanyInfo."VAT Registration No.") { }
            column(CompanyRegistrationNo; CompanyInfo."Registration No.") { }
            column(CompanyPhoneNo; CompanyInfo."Phone No.") { }
            column(CompanyEMail; CompanyInfo."E-Mail") { }
            column(CompanyHomePage; CompanyInfo."Home Page") { }
            column(CompanyBankName; CompanyInfo."Bank Name") { }
            column(CompanyIBAN; CompanyInfo.IBAN) { }
            column(CompanySWIFT; CompanyInfo."SWIFT Code") { }
            column(CompanyPicture; CompanyInfo.Picture) { }
            column(BillToAddress1; BillToAddr[1]) { }
            column(BillToAddress2; BillToAddr[2]) { }
            column(BillToAddress3; BillToAddr[3]) { }
            column(BillToAddress4; BillToAddr[4]) { }
            column(BillToAddress5; BillToAddr[5]) { }
            column(BillToAddress6; BillToAddr[6]) { }
            column(BillToAddress7; BillToAddr[7]) { }
            column(ShipToAddress1; ShipToAddr[1]) { }
            column(ShipToAddress2; ShipToAddr[2]) { }
            column(ShipToAddress3; ShipToAddr[3]) { }
            column(ShipToAddress4; ShipToAddr[4]) { }
            column(ShipToAddress5; ShipToAddr[5]) { }
            column(ShipToAddress6; ShipToAddr[6]) { }
            column(ShipToAddress7; ShipToAddr[7]) { }

            dataitem(Line; "Sales Invoice Line")
            {
                DataItemLinkReference = Header;
                DataItemLink = "Document No." = field("No.");
                DataItemTableView = sorting("Document No.", "Line No.");

                column(LineNo; "Line No.") { }
                column(ItemNo; "No.") { }
                column(Description; Description) { }
                column(Description2; "Description 2") { }
                column(Quantity; LineQuantityText) { }
                column(UnitOfMeasure; "Unit of Measure Code") { }
                column(UnitPrice; LineUnitPriceText) { }
                column(LineDiscountPct; LineDiscountText) { }
                column(LineAmountExclVAT; LineAmountText) { }
                column(VATPct; LineVATPctText) { }

                trigger OnAfterGetRecord()
                begin
                    if (Type = Type::" ") and (Description = '') then
                        CurrReport.Skip();

                    LineQuantityText := '';
                    LineUnitPriceText := '';
                    LineDiscountText := '';
                    LineAmountText := '';
                    LineVATPctText := '';
                    if Type = Type::" " then
                        exit;

                    LineQuantityText := Format(Quantity, 0, '<Precision,0:5><Standard Format,0>');
                    LineUnitPriceText := Format("Unit Price", 0, '<Precision,2:5><Standard Format,0>');
                    if "Line Discount %" <> 0 then
                        LineDiscountText := Format("Line Discount %", 0, '<Precision,0:2><Standard Format,0>');
                    LineAmountText := FormatAmount(Amount);
                    LineVATPctText := Format("VAT %", 0, '<Precision,0:2><Standard Format,0>');
                end;
            }

            dataitem(VATBreakdown; "VAT Amount Line")
            {
                UseTemporary = true;

                column(VATIdentifier; "VAT Identifier") { }
                column(VATBreakdownPct; Format("VAT %", 0, '<Precision,0:2><Standard Format,0>')) { }
                column(VATBase; FormatAmount("VAT Base")) { }
                column(VATAmount; FormatAmount("VAT Amount")) { }

                trigger OnPreDataItem()
                var
                    SalesInvLine: Record "Sales Invoice Line";
                begin
                    VATBreakdown.DeleteAll();
                    SalesInvLine.CalcVATAmountLines(Header, VATBreakdown);
                end;
            }

            trigger OnAfterGetRecord()
            begin
                CurrReport.Language := LanguageMgt.GetLanguageIdOrDefault("Language Code");
                CurrReport.FormatRegion := LanguageMgt.GetFormatRegionOrDefault("Format Region");

                FormatAddress.SalesInvBillTo(BillToAddr, Header);
                FormatAddress.SalesInvShipTo(ShipToAddr, BillToAddr, Header);

                CalcFields(Amount, "Amount Including VAT");

                CurrencyCode := "Currency Code";
                if CurrencyCode = '' then
                    CurrencyCode := GLSetup."LCY Code";

                PaymentTermsDescription := GetPaymentTermsDescription("Payment Terms Code", "Language Code");
                PaymentMethodDescription := GetPaymentMethodDescription("Payment Method Code", "Language Code");
                ShipmentMethodDescription := GetShipmentMethodDescription("Shipment Method Code", "Language Code");
            end;
        }
    }

    rendering
    {
        layout(KRXSalesInvoiceWord)
        {
            Type = Word;
            LayoutFile = './src/Layout/KRXSalesInvoice.docx';
            Caption = 'Kralex Sales Invoice (Word)';
            Summary = 'Sales invoice with VAT specification and bank details.';
        }
    }

    labels
    {
        DocumentTitleLbl = 'INVOICE';
        DocumentNoLbl = 'Invoice No.';
        PostingDateLbl = 'Invoice Date';
        DueDateLbl = 'Due Date';
        ShipmentDateLbl = 'Delivery Date';
        OrderNoLbl = 'Order No.';
        ExternalDocumentNoLbl = 'Customer Order No.';
        CustomerNoLbl = 'Customer No.';
        SupplierLbl = 'Supplier';
        CustomerLbl = 'Customer';
        ShipToLbl = 'Delivery Address';
        VATRegNoLbl = 'VAT Reg. No.';
        RegistrationNoLbl = 'Trade Reg. No.';
        PhoneLbl = 'Phone';
        EMailLbl = 'E-mail';
        BankLbl = 'Bank';
        IBANLbl = 'IBAN';
        SWIFTLbl = 'SWIFT';
        CurrencyLbl = 'Currency';
        PaymentTermsLbl = 'Payment Terms';
        PaymentMethodLbl = 'Payment Method';
        ShipmentMethodLbl = 'Delivery Terms';
        ItemNoLbl = 'Item No.';
        DescriptionLbl = 'Description';
        QuantityLbl = 'Quantity';
        UnitOfMeasureLbl = 'Unit';
        UnitPriceLbl = 'Unit Price';
        LineDiscountLbl = 'Disc. %';
        VATPctLbl = 'VAT %';
        LineAmountLbl = 'Amount excl. VAT';
        VATSpecificationLbl = 'VAT Specification';
        VATIdentifierLbl = 'VAT Identifier';
        VATBaseLbl = 'VAT Base';
        VATAmountLbl = 'VAT Amount';
        TotalExclVATLbl = 'Total excl. VAT';
        TotalVATLbl = 'Total VAT';
        TotalInclVATLbl = 'Total Amount Due';
        ThankYouLbl = 'Thank you for your business.';
    }

    trigger OnPreReport()
    begin
        CompanyInfo.Get();
        CompanyInfo.CalcFields(Picture);
        FormatAddress.Company(CompanyAddr, CompanyInfo);
        GLSetup.Get();
    end;

    var
        CompanyInfo: Record "Company Information";
        GLSetup: Record "General Ledger Setup";
        FormatAddress: Codeunit "Format Address";
        LanguageMgt: Codeunit Language;
        AutoFormat: Codeunit "Auto Format";
        CompanyAddr: array[8] of Text[100];
        BillToAddr: array[8] of Text[100];
        ShipToAddr: array[8] of Text[100];
        CurrencyCode: Code[10];
        PaymentTermsDescription: Text[100];
        PaymentMethodDescription: Text[100];
        ShipmentMethodDescription: Text[100];
        LineQuantityText: Text;
        LineUnitPriceText: Text;
        LineDiscountText: Text;
        LineAmountText: Text;
        LineVATPctText: Text;

    local procedure FormatAmount(Value: Decimal): Text
    begin
        exit(Format(Value, 0, AutoFormat.ResolveAutoFormat(Enum::"Auto Format"::AmountFormat, Header."Currency Code")));
    end;

    local procedure GetPaymentTermsDescription(PaymentTermsCode: Code[10]; LanguageCode: Code[10]): Text[100]
    var
        PaymentTerms: Record "Payment Terms";
    begin
        if not PaymentTerms.Get(PaymentTermsCode) then
            exit('');
        PaymentTerms.TranslateDescription(PaymentTerms, LanguageCode);
        exit(PaymentTerms.Description);
    end;

    local procedure GetPaymentMethodDescription(PaymentMethodCode: Code[10]; LanguageCode: Code[10]): Text[100]
    var
        PaymentMethod: Record "Payment Method";
    begin
        if not PaymentMethod.Get(PaymentMethodCode) then
            exit('');
        PaymentMethod.TranslateDescription(LanguageCode);
        exit(PaymentMethod.Description);
    end;

    local procedure GetShipmentMethodDescription(ShipmentMethodCode: Code[10]; LanguageCode: Code[10]): Text[100]
    var
        ShipmentMethod: Record "Shipment Method";
    begin
        if not ShipmentMethod.Get(ShipmentMethodCode) then
            exit('');
        ShipmentMethod.TranslateDescription(ShipmentMethod, LanguageCode);
        exit(ShipmentMethod.Description);
    end;
}
