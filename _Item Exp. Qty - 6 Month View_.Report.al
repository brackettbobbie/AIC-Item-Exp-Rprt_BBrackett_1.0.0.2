report 50127 "Item Exp. Qty - 6 Month View"
{
    Caption = 'Item Expiration Quantity - 6 Month View (COSHH)';
    ApplicationArea = All;
    UsageCategory = ReportsAndAnalysis;
    AdditionalSearchTerms = '50127, JWR, COSHH';
    DefaultLayout = Word;
    WordLayout = 'ItemExpQty6Month.docx';

    dataset
    {
        dataitem(Item; Item)
        {
            DataItemTableView = sorting("No.")where(Type=const(Inventory), "Inventory Posting Group"=const('COSHH'), Inventory=filter(>0));

            column(ItemNo; "No.")
            {
            }
            column(Description; Description)
            {
            }
            column(InventoryPostingGroup; "Inventory Posting Group")
            {
            }
            column(BaseUnitOfMeasure; "Base Unit of Measure")
            {
            }
            column(EndingDate; EndingDate)
            {
            }
            // Total Inventory Columns
            column(TotalInventory; TotalInventory)
            {
            }
            column(TotalExpiringBefore; TotalExpiringBefore)
            {
            }
            column(TotalExpiringAfter; TotalExpiringAfter)
            {
            }
            column(TotalAvailable; TotalAvailable)
            {
            }
            // Headers for 6 months
            column(Month1Header; Month1Name)
            {
            }
            column(Month2Header; Month2Name)
            {
            }
            column(Month3Header; Month3Name)
            {
            }
            column(Month4Header; Month4Name)
            {
            }
            column(Month5Header; Month5Name)
            {
            }
            column(Month6Header; Month6Name)
            {
            }
            // Expiration Quantities for 6 months
            column(Month1Quantity; Month1Qty)
            {
            }
            column(Month2Quantity; Month2Qty)
            {
            }
            column(Month3Quantity; Month3Qty)
            {
            }
            column(Month4Quantity; Month4Qty)
            {
            }
            column(Month5Quantity; Month5Qty)
            {
            }
            column(Month6Quantity; Month6Qty)
            {
            }
            trigger OnPreDataItem()
            begin
                // Set the ending date if it's not already set
                if EndingDate = 0D then EndingDate:=WorkDate();
                // Set up the names for the 6 months we're reporting on
                SetMonthNames();
            end;
            trigger OnAfterGetRecord()
            begin
                // Reset totals for each new item
                ClearTotals();
                // Process Item Ledger Entries and calculate quantities
                // We pass the Item No. to the procedure to maintain context
                ProcessItemLedgerEntries("No.");
                // After processing, skip items with no inventory
                // This ensures we only include items with actual inventory in our report
                if TotalInventory = 0 then CurrReport.Skip();
            end;
        }
    }
    requestpage
    {
        SaveValues = true;

        layout
        {
            area(Content)
            {
                group(Options)
                {
                    Caption = 'Options';

                    field(EndingDateField; EndingDate)
                    {
                        ApplicationArea = All;
                        Caption = 'Ending Date';
                        ToolTip = 'Specifies the ending date for the 6-month period';

                        trigger OnValidate()
                        begin
                            if EndingDate = 0D then EndingDate:=WorkDate();
                        end;
                    }
                }
            }
        }
    }
    var EndingDate: Date;
    TotalInventory: Decimal;
    TotalExpiringBefore: Decimal;
    TotalExpiringAfter: Decimal;
    TotalAvailable: Decimal;
    Month1Qty: Decimal;
    Month2Qty: Decimal;
    Month3Qty: Decimal;
    Month4Qty: Decimal;
    Month5Qty: Decimal;
    Month6Qty: Decimal;
    Month1Name: Text[30];
    Month2Name: Text[30];
    Month3Name: Text[30];
    Month4Name: Text[30];
    Month5Name: Text[30];
    Month6Name: Text[30];
    local procedure ClearTotals()
    begin
        // Reset all totals to zero for each new item
        Clear(TotalInventory);
        Clear(TotalExpiringBefore);
        Clear(TotalExpiringAfter);
        Clear(TotalAvailable);
        Clear(Month1Qty);
        Clear(Month2Qty);
        Clear(Month3Qty);
        Clear(Month4Qty);
        Clear(Month5Qty);
        Clear(Month6Qty);
    end;
    local procedure ProcessItemLedgerEntries(ItemNo: Code[20])
    var
        ItemLedgerEntry: Record "Item Ledger Entry";
    begin
        // Initialize TotalInventory to 0 for this item
        TotalInventory:=0;
        // Set up filters for the Item Ledger Entry records we want to process
        ItemLedgerEntry.SetRange("Item No.", ItemNo);
        ItemLedgerEntry.SetFilter("Remaining Quantity", '>0');
        ItemLedgerEntry.SetRange("Entry Type", ItemLedgerEntry."Entry Type"::Purchase);
        ItemLedgerEntry.SetRange("Location Code", 'RIVER');
        if ItemLedgerEntry.FindSet()then repeat // Only process entries with a valid expiration date
                if ItemLedgerEntry."Expiration Date" <> 0D then begin
                    // Accumulate TotalInventory
                    TotalInventory+=ItemLedgerEntry."Remaining Quantity";
                    // Expiration Categorization
                    if ItemLedgerEntry."Expiration Date" < CalcDate('<-5M>', EndingDate)then TotalExpiringBefore+=ItemLedgerEntry."Remaining Quantity"
                    else if ItemLedgerEntry."Expiration Date" > EndingDate then TotalExpiringAfter+=ItemLedgerEntry."Remaining Quantity"
                        else
                            TotalAvailable+=ItemLedgerEntry."Remaining Quantity";
                    // Calculate Month-specific Expiration Quantities
                    CheckAndUpdateQuantities(ItemLedgerEntry."Expiration Date", ItemLedgerEntry."Remaining Quantity");
                end;
            until ItemLedgerEntry.Next() = 0;
    // At this point, TotalInventory and all other quantities have been fully calculated for this item
    end;
    local procedure CheckAndUpdateQuantities(ExpDate: Date; ItemQty: Decimal)
    var
        MonthStart: Date;
        MonthEnd: Date;
    begin
        // Month 1 (current month)
        MonthStart:=CalcDate('<-CM>', EndingDate);
        MonthEnd:=EndingDate;
        if(ExpDate >= MonthStart) and (ExpDate <= MonthEnd)then Month1Qty+=ItemQty
        else
        begin
            // Month 2
            MonthEnd:=CalcDate('<-1D>', MonthStart);
            MonthStart:=CalcDate('<-CM>', MonthEnd);
            if(ExpDate >= MonthStart) and (ExpDate <= MonthEnd)then Month2Qty+=ItemQty
            else
            begin
                // Month 3
                MonthEnd:=CalcDate('<-1D>', MonthStart);
                MonthStart:=CalcDate('<-CM>', MonthEnd);
                if(ExpDate >= MonthStart) and (ExpDate <= MonthEnd)then Month3Qty+=ItemQty
                else
                begin
                    // Month 4
                    MonthEnd:=CalcDate('<-1D>', MonthStart);
                    MonthStart:=CalcDate('<-CM>', MonthEnd);
                    if(ExpDate >= MonthStart) and (ExpDate <= MonthEnd)then Month4Qty+=ItemQty
                    else
                    begin
                        // Month 5
                        MonthEnd:=CalcDate('<-1D>', MonthStart);
                        MonthStart:=CalcDate('<-CM>', MonthEnd);
                        if(ExpDate >= MonthStart) and (ExpDate <= MonthEnd)then Month5Qty+=ItemQty
                        else
                        begin
                            // Month 6
                            MonthEnd:=CalcDate('<-1D>', MonthStart);
                            MonthStart:=CalcDate('<-CM>', MonthEnd);
                            if(ExpDate >= MonthStart) and (ExpDate <= MonthEnd)then Month6Qty+=ItemQty;
                        end;
                    end;
                end;
            end;
        end;
    end;
    local procedure SetMonthNames()
    var
        TempDate: Date;
    begin
        // Current month
        Month1Name:=Format(EndingDate, 0, '<Month Text>');
        // Previous months
        TempDate:=CalcDate('<-1M>', EndingDate);
        Month2Name:=Format(TempDate, 0, '<Month Text>');
        TempDate:=CalcDate('<-2M>', EndingDate);
        Month3Name:=Format(TempDate, 0, '<Month Text>');
        TempDate:=CalcDate('<-3M>', EndingDate);
        Month4Name:=Format(TempDate, 0, '<Month Text>');
        TempDate:=CalcDate('<-4M>', EndingDate);
        Month5Name:=Format(TempDate, 0, '<Month Text>');
        TempDate:=CalcDate('<-5M>', EndingDate);
        Month6Name:=Format(TempDate, 0, '<Month Text>');
    end;
}
