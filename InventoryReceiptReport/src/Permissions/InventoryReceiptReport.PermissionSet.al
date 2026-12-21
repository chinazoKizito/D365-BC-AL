permissionset 50130 "INVT RECPT REPORT"
{
    Assignable = true;
    Caption = 'Inventory Receipt Report';

    Permissions =
        report "Inventory Receipt Document" = X,
        tabledata "Invt. Document Header" = R,
        tabledata "Invt. Document Line" = R,
        tabledata "Company Information" = R,
        tabledata Location = R;
}