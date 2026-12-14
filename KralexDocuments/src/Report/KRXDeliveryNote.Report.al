namespace Kralex.Documents;

using Microsoft.Foundation.Address;
using Microsoft.Foundation.Company;
using Microsoft.Foundation.Shipping;
using Microsoft.Inventory.Ledger;
using Microsoft.Sales.History;
using System.Globalization;

/// <summary>
/// Delivery note (aviz de insotire a marfii) printed from a posted sales shipment.
/// One row per shipment line and lot. All fixed texts are labels, translated through XLIFF.
/// </summary>
report 50100 "KRX Delivery Note"
{
    Caption = 'Delivery Note (Kralex)';
    ApplicationArea = Basic, Suite;
    UsageCategory = ReportsAndAnalysis;
    DefaultRenderingLayout = KRXDeliveryNoteWord;
    WordMergeDataItem = Header;
    PreviewMode = PrintLayout;

    dataset
    {
        dataitem(Header; "Sales Shipment Header")
        {
            DataItemTableView = sorting("No.");
            RequestFilterFields = "No.", "Sell-to Customer No.", "Posting Date";
            RequestFilterHeading = 'Posted Sales Shipment';

            column(DocumentNo; "No.") { }
            column(PostingDate; Format("Posting Date")) { }
            column(ShipmentDate; Format("Shipment Date")) { }
            column(OrderNo; "Order No.") { }
            column(ExternalDocumentNo; "External Document No.") { }
            column(YourReference; "Your Reference") { }
            column(CustomerNo; "Sell-to Customer No.") { }
            column(CustomerVATRegNo; "VAT Registration No.") { }
            column(ShipmentMethodDescription; ShipmentMethodDescription) { }
            column(ShippingAgentName; ShippingAgentName) { }
            column(PackageTrackingNo; "Package Tracking No.") { }
            column(TotalNetWeight; FormatWeight(TotalNetWeight)) { }
            column(TotalGrossWeight; FormatWeight(TotalGrossWeight)) { }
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
            column(CompanyPicture; CompanyInfo.Picture) { }
            column(SellToAddress1; SellToAddr[1]) { }
            column(SellToAddress2; SellToAddr[2]) { }
            column(SellToAddress3; SellToAddr[3]) { }
            column(SellToAddress4; SellToAddr[4]) { }
            column(SellToAddress5; SellToAddr[5]) { }
            column(SellToAddress6; SellToAddr[6]) { }
            column(SellToAddress7; SellToAddr[7]) { }
            column(ShipToAddress1; ShipToAddr[1]) { }
            column(ShipToAddress2; ShipToAddr[2]) { }
            column(ShipToAddress3; ShipToAddr[3]) { }
            column(ShipToAddress4; ShipToAddr[4]) { }
            column(ShipToAddress5; ShipToAddr[5]) { }
            column(ShipToAddress6; ShipToAddr[6]) { }
            column(ShipToAddress7; ShipToAddr[7]) { }

            dataitem(Line; "Item Ledger Entry")
            {
                UseTemporary = true;
                DataItemTableView = sorting("Entry No.");

                column(ItemNo; "Item No.") { }
                column(Description; Description) { }
                column(LotNo; "Lot No.") { }
                column(ExpirationDate; Format("Expiration Date")) { }
                column(Quantity; FormatQuantity(Quantity)) { }
                column(UnitOfMeasure; "Unit of Measure Code") { }
                column(NetWeight; FormatWeight(LineNetWeight)) { }
                column(GrossWeight; FormatWeight(LineGrossWeight)) { }

                trigger OnPreDataItem()
                begin
                    ShipmentLineBuffer.Fill(Header, false, Line);
                end;

                trigger OnAfterGetRecord()
                var
                    SalesShptLine: Record "Sales Shipment Line";
                begin
                    LineNetWeight := 0;
                    LineGrossWeight := 0;
                    if SalesShptLine.Get("Document No.", "Document Line No.") then begin
                        LineNetWeight := Quantity * SalesShptLine."Net Weight";
                        LineGrossWeight := Quantity * SalesShptLine."Gross Weight";
                    end;
                end;
            }

            trigger OnAfterGetRecord()
            begin
                CurrReport.Language := LanguageMgt.GetLanguageIdOrDefault("Language Code");
                CurrReport.FormatRegion := LanguageMgt.GetFormatRegionOrDefault("Format Region");

                FormatAddress.SalesShptSellTo(SellToAddr, Header);
                FormatAddress.SalesShptShipTo(ShipToAddr, Header);

                ShipmentMethodDescription := GetShipmentMethodDescription("Shipment Method Code", "Language Code");
                ShippingAgentName := GetShippingAgentName("Shipping Agent Code");
                CalcTotalWeights("No.");
            end;
        }
    }

    rendering
    {
        layout(KRXDeliveryNoteWord)
        {
            Type = Word;
            LayoutFile = './src/Layout/KRXDeliveryNote.docx';
            Caption = 'Kralex Delivery Note (Word)';
            Summary = 'Delivery note with lot numbers, expiration dates and weights.';
        }
    }

    labels
    {
        DocumentTitleLbl = 'DELIVERY NOTE';
        DocumentNoLbl = 'Delivery Note No.';
        PostingDateLbl = 'Date';
        ShipmentDateLbl = 'Shipment Date';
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
        ShipmentMethodLbl = 'Delivery Terms';
        ShippingAgentLbl = 'Carrier';
        ItemNoLbl = 'Item No.';
        DescriptionLbl = 'Description';
        LotNoLbl = 'Lot No.';
        ExpirationDateLbl = 'Expiry Date';
        QuantityLbl = 'Quantity';
        UnitOfMeasureLbl = 'Unit';
        NetWeightLbl = 'Net Weight (kg)';
        GrossWeightLbl = 'Gross Weight (kg)';
        TotalLbl = 'Total';
        DelegateLbl = 'Delegate / Driver';
        IdentityDocumentLbl = 'ID Document';
        VehicleNoLbl = 'Vehicle No.';
        IssuedByLbl = 'Issued by';
        ReceivedByLbl = 'Received by';
        SignatureLbl = 'Signature';
    }

    trigger OnPreReport()
    begin
        CompanyInfo.Get();
        CompanyInfo.CalcFields(Picture);
        FormatAddress.Company(CompanyAddr, CompanyInfo);
    end;

    var
        CompanyInfo: Record "Company Information";
        FormatAddress: Codeunit "Format Address";
        LanguageMgt: Codeunit Language;
        ShipmentLineBuffer: Codeunit "KRX Shipment Line Buffer";
        CompanyAddr: array[8] of Text[100];
        SellToAddr: array[8] of Text[100];
        ShipToAddr: array[8] of Text[100];
        ShipmentMethodDescription: Text[100];
        ShippingAgentName: Text[50];
        TotalNetWeight: Decimal;
        TotalGrossWeight: Decimal;
        LineNetWeight: Decimal;
        LineGrossWeight: Decimal;

    local procedure CalcTotalWeights(DocumentNo: Code[20])
    var
        SalesShptLine: Record "Sales Shipment Line";
    begin
        TotalNetWeight := 0;
        TotalGrossWeight := 0;
        SalesShptLine.SetRange("Document No.", DocumentNo);
        if SalesShptLine.FindSet() then
            repeat
                TotalNetWeight += SalesShptLine.Quantity * SalesShptLine."Net Weight";
                TotalGrossWeight += SalesShptLine.Quantity * SalesShptLine."Gross Weight";
            until SalesShptLine.Next() = 0;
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

    local procedure GetShippingAgentName(ShippingAgentCode: Code[10]): Text[50]
    var
        ShippingAgent: Record "Shipping Agent";
    begin
        if not ShippingAgent.Get(ShippingAgentCode) then
            exit('');
        exit(ShippingAgent.Name);
    end;

    local procedure FormatQuantity(Value: Decimal): Text
    begin
        exit(Format(Value, 0, '<Precision,0:5><Standard Format,0>'));
    end;

    local procedure FormatWeight(Value: Decimal): Text
    begin
        if Value = 0 then
            exit('');
        exit(Format(Value, 0, '<Precision,2:3><Standard Format,0>'));
    end;
}
