namespace Kralex.Documents;

using Microsoft.Foundation.Address;
using Microsoft.Foundation.Company;
using Microsoft.Inventory.Ledger;
using Microsoft.Sales.History;
using System.Globalization;

/// <summary>
/// Declaration of conformity for the products delivered with a posted sales shipment,
/// listing item, lot, expiration date and quantity.
/// The declaration wording is kept in labels so Quality can adjust and translate it.
/// </summary>
report 50102 "KRX Declaration of Conformity"
{
    Caption = 'Declaration of Conformity (Kralex)';
    ApplicationArea = Basic, Suite;
    UsageCategory = ReportsAndAnalysis;
    DefaultRenderingLayout = KRXDeclConformityWord;
    WordMergeDataItem = Header;
    PreviewMode = PrintLayout;

    dataset
    {
        dataitem(Header; "Sales Shipment Header")
        {
            DataItemTableView = sorting("No.");
            RequestFilterFields = "No.", "Sell-to Customer No.", "Posting Date";
            RequestFilterHeading = 'Posted Sales Shipment';

            column(DeclarationNo; "No.") { }
            column(DeclarationDate; Format("Posting Date")) { }
            column(DeliveryNoteNo; "No.") { }
            column(OrderNo; "Order No.") { }
            column(ExternalDocumentNo; "External Document No.") { }
            column(CustomerNo; "Sell-to Customer No.") { }
            column(CompanyName; CompanyInfo.Name) { }
            column(CompanyAddress1; CompanyAddr[1]) { }
            column(CompanyAddress2; CompanyAddr[2]) { }
            column(CompanyAddress3; CompanyAddr[3]) { }
            column(CompanyAddress4; CompanyAddr[4]) { }
            column(CompanyAddress5; CompanyAddr[5]) { }
            column(CompanyAddress6; CompanyAddr[6]) { }
            column(CompanyCity; CompanyInfo.City) { }
            column(CompanyVATRegNo; CompanyInfo."VAT Registration No.") { }
            column(CompanyRegistrationNo; CompanyInfo."Registration No.") { }
            column(CompanyPicture; CompanyInfo.Picture) { }
            column(SellToAddress1; SellToAddr[1]) { }
            column(SellToAddress2; SellToAddr[2]) { }
            column(SellToAddress3; SellToAddr[3]) { }
            column(SellToAddress4; SellToAddr[4]) { }
            column(SellToAddress5; SellToAddr[5]) { }
            column(SellToAddress6; SellToAddr[6]) { }
            column(SellToAddress7; SellToAddr[7]) { }

            dataitem(Line; "Item Ledger Entry")
            {
                UseTemporary = true;
                DataItemTableView = sorting("Entry No.");

                column(ItemNo; "Item No.") { }
                column(Description; Description) { }
                column(LotNo; "Lot No.") { }
                column(ExpirationDate; Format("Expiration Date")) { }
                column(Quantity; Format(Quantity, 0, '<Precision,0:5><Standard Format,0>')) { }
                column(UnitOfMeasure; "Unit of Measure Code") { }

                trigger OnPreDataItem()
                begin
                    ShipmentLineBuffer.Fill(Header, true, Line);
                end;
            }

            trigger OnAfterGetRecord()
            begin
                CurrReport.Language := LanguageMgt.GetLanguageIdOrDefault("Language Code");
                CurrReport.FormatRegion := LanguageMgt.GetFormatRegionOrDefault("Format Region");

                FormatAddress.SalesShptSellTo(SellToAddr, Header);
            end;
        }
    }

    rendering
    {
        layout(KRXDeclConformityWord)
        {
            Type = Word;
            LayoutFile = './src/Layout/KRXDeclConformity.docx';
            Caption = 'Kralex Declaration of Conformity (Word)';
            Summary = 'Declaration of conformity per delivery, with lots and expiration dates.';
        }
    }

    labels
    {
        DocumentTitleLbl = 'DECLARATION OF CONFORMITY';
        DeclarationNoLbl = 'Declaration No.';
        DateLbl = 'Date';
        ManufacturerLbl = 'Manufacturer / Supplier';
        CustomerLbl = 'Customer';
        DeliveryNoteNoLbl = 'Delivery Note No.';
        OrderNoLbl = 'Order No.';
        ExternalDocumentNoLbl = 'Customer Order No.';
        VATRegNoLbl = 'VAT Reg. No.';
        RegistrationNoLbl = 'Trade Reg. No.';
        IntroLbl = 'We, the undersigned, declare on our own responsibility that the products listed below, delivered with the delivery note referenced above:';
        Statement1Lbl = 'have been manufactured, stored and handled under the food safety management system of our company, based on HACCP principles;';
        Statement2Lbl = 'comply with the applicable food safety and hygiene requirements, including Regulation (EC) No 178/2002 and Regulation (EC) No 852/2004;';
        Statement3Lbl = 'are labelled in accordance with Regulation (EU) No 1169/2011 and comply with the product specification agreed with the customer.';
        ItemNoLbl = 'Item No.';
        DescriptionLbl = 'Product';
        LotNoLbl = 'Lot No.';
        ExpirationDateLbl = 'Expiry Date';
        QuantityLbl = 'Quantity';
        UnitOfMeasureLbl = 'Unit';
        PlaceDateLbl = 'Place and date';
        SignedForLbl = 'Signed for and on behalf of';
        NamePositionLbl = 'Name and position';
        SignatureLbl = 'Signature and stamp';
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
}
