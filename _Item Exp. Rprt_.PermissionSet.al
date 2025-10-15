permissionset 50104 "Item Exp. Rprt"
{
    Assignable = true;
    Caption = 'Item Expiration Report';
    Permissions = report "Item Exp. Qty - 6 Month View"=X,
        tabledata "Item Ledger Entry"=R,
        tabledata Item=R;
}
