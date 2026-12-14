namespace Kralex.Documents;

using Microsoft.Inventory.Ledger;
using Microsoft.Sales.History;

/// <summary>
/// Builds one buffer row per shipment line and lot, so delivery notes and
/// declarations of conformity can list lot numbers and expiration dates.
/// Lines without lot tracking produce a single row with an empty lot.
/// </summary>
codeunit 50100 "KRX Shipment Line Buffer"
{
    procedure Fill(SalesShptHeader: Record "Sales Shipment Header"; OnlyItems: Boolean; var TempBuffer: Record "Item Ledger Entry" temporary)
    var
        SalesShptLine: Record "Sales Shipment Line";
        ItemLedgEntry: Record "Item Ledger Entry";
        EntryNo: Integer;
    begin
        TempBuffer.Reset();
        TempBuffer.DeleteAll();

        SalesShptLine.SetRange("Document No.", SalesShptHeader."No.");
        if not SalesShptLine.FindSet() then
            exit;

        repeat
            if IncludeLine(SalesShptLine, OnlyItems) then begin
                ItemLedgEntry.Reset();
                ItemLedgEntry.SetRange("Document No.", SalesShptLine."Document No.");
                ItemLedgEntry.SetRange("Document Type", ItemLedgEntry."Document Type"::"Sales Shipment");
                ItemLedgEntry.SetRange("Document Line No.", SalesShptLine."Line No.");
                ItemLedgEntry.SetFilter("Lot No.", '<>%1', '');
                if (SalesShptLine.Type = SalesShptLine.Type::Item) and ItemLedgEntry.FindSet() then
                    repeat
                        AddRow(TempBuffer, EntryNo, SalesShptLine, ItemLedgEntry."Lot No.", ItemLedgEntry."Expiration Date",
                          ToDocumentUoM(-ItemLedgEntry.Quantity, SalesShptLine."Qty. per Unit of Measure"));
                    until ItemLedgEntry.Next() = 0
                else
                    AddRow(TempBuffer, EntryNo, SalesShptLine, '', 0D, SalesShptLine.Quantity);
            end;
        until SalesShptLine.Next() = 0;
    end;

    local procedure IncludeLine(SalesShptLine: Record "Sales Shipment Line"; OnlyItems: Boolean): Boolean
    begin
        if OnlyItems then
            exit((SalesShptLine.Type = SalesShptLine.Type::Item) and (SalesShptLine.Quantity <> 0));

        if SalesShptLine.Type = SalesShptLine.Type::" " then
            exit(SalesShptLine.Description <> '');

        exit(SalesShptLine.Quantity <> 0);
    end;

    local procedure ToDocumentUoM(QtyBase: Decimal; QtyPerUoM: Decimal): Decimal
    begin
        if QtyPerUoM = 0 then
            exit(QtyBase);
        exit(Round(QtyBase / QtyPerUoM, 0.00001));
    end;

    local procedure AddRow(var TempBuffer: Record "Item Ledger Entry" temporary; var EntryNo: Integer; SalesShptLine: Record "Sales Shipment Line"; LotNo: Code[50]; ExpirationDate: Date; Qty: Decimal)
    begin
        EntryNo += 1;
        TempBuffer.Init();
        TempBuffer."Entry No." := EntryNo;
        TempBuffer."Document No." := SalesShptLine."Document No.";
        TempBuffer."Document Line No." := SalesShptLine."Line No.";
        TempBuffer."Item No." := SalesShptLine."No.";
        TempBuffer."Variant Code" := SalesShptLine."Variant Code";
        TempBuffer.Description := SalesShptLine.Description;
        TempBuffer."Lot No." := LotNo;
        TempBuffer."Expiration Date" := ExpirationDate;
        TempBuffer.Quantity := Qty;
        TempBuffer."Unit of Measure Code" := SalesShptLine."Unit of Measure Code";
        TempBuffer."Qty. per Unit of Measure" := SalesShptLine."Qty. per Unit of Measure";
        TempBuffer.Insert();
    end;
}
