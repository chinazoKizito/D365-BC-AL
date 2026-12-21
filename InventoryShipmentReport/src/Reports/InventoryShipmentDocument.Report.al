report 50140 "Inventory Shipment Document"
{
    Caption = 'Inventory Shipment Document';
    UsageCategory = None;
    DefaultRenderingLayout = RDLC;

    dataset
    {
        dataitem(Header; "Invt. Document Header")
        {
            DataItemTableView = sorting("Document Type", "No.") where("Document Type" = const(Shipment));
            RequestFilterFields = "No.", "Posting Date", "Location Code";

            // Company
            column(CompanyName; CompanyInfo.Name) { }
            column(CompanyAddress; CompanyInfo.Address) { }
            column(CompanyAddress2; CompanyInfo."Address 2") { }
            column(CompanyCity; CompanyInfo.City) { }
            column(CompanyPhone; CompanyInfo."Phone No.") { }
            column(CompanyEmail; CompanyInfo."E-Mail") { }
            column(CompanyLogo; CompanyInfo.Picture) { }

            // Document
            column(DocNo; "No.") { }
            column(LocationCode; "Location Code") { }
            column(LocationName; LocationName) { }
            column(PostingDate; PostingDateTxt) { }
            column(DocumentDate; DocumentDateTxt) { }
            column(PostingDescription; "Posting Description") { }
            column(ExtDocNo; "External Document No.") { }
            column(Dim1Code; "Shortcut Dimension 1 Code") { }
            column(Dim2Code; "Shortcut Dimension 2 Code") { }
            column(TotalQty; TotalQty) { }
            column(TotalAmount; TotalAmount) { }
            column(PrintedBy; PrintedByTxt) { }

            // Captions (kept as columns so RDLC, Word and Excel all share them)
            column(TitleLbl; TitleLbl) { }
            column(DocNoLbl; DocNoLbl) { }
            column(LocationLbl; LocationLbl) { }
            column(PostingDateLbl; PostingDateLbl) { }
            column(DocumentDateLbl; DocumentDateLbl) { }
            column(DescriptionLbl; DescriptionLbl) { }
            column(ExtDocNoLbl; ExtDocNoLbl) { }
            column(Dim1Lbl; Dim1Lbl) { }
            column(Dim2Lbl; Dim2Lbl) { }
            column(ItemNoLbl; ItemNoLbl) { }
            column(LineDescLbl; LineDescLbl) { }
            column(UoMLbl; UoMLbl) { }
            column(QtyLbl; QtyLbl) { }
            column(UnitAmtLbl; UnitAmtLbl) { }
            column(AmtLbl; AmtLbl) { }
            column(TotalLbl; TotalLbl) { }
            column(PreparedByLbl; PreparedByLbl) { }
            column(AuthorisedByLbl; AuthorisedByLbl) { }
            column(ReceivedByLbl; ReceivedByLbl) { }
            column(PageLbl; PageLbl) { }

            dataitem(Line; "Invt. Document Line")
            {
                DataItemLink = "Document Type" = field("Document Type"), "Document No." = field("No.");
                DataItemTableView = sorting("Document Type", "Document No.", "Line No.");

                column(LineNo; "Line No.") { }
                column(ItemNo; "Item No.") { }
                column(LineDescription; Description) { }
                column(UoM; "Unit of Measure Code") { }
                column(Qty; Quantity) { }
                column(UnitAmount; "Unit Amount") { }
                column(LineAmount; Amount) { }
            }

            trigger OnAfterGetRecord()
            var
                InvtDocLine: Record "Invt. Document Line";
            begin
                LocationName := '';
                if "Location Code" <> '' then
                    if Location.Get("Location Code") then
                        LocationName := Location.Name;

                PostingDateTxt := Format("Posting Date", 0, '<Day,2>/<Month,2>/<Year4>');
                DocumentDateTxt := Format("Document Date", 0, '<Day,2>/<Month,2>/<Year4>');

                TotalQty := 0;
                TotalAmount := 0;
                InvtDocLine.SetRange("Document Type", "Document Type");
                InvtDocLine.SetRange("Document No.", "No.");
                if InvtDocLine.FindSet() then
                    repeat
                        TotalQty += InvtDocLine.Quantity;
                        TotalAmount += InvtDocLine.Amount;
                    until InvtDocLine.Next() = 0;
            end;
        }
    }

    rendering
    {
        layout(RDLC)
        {
            Type = RDLC;
            LayoutFile = 'src/Reports/Layouts/InventoryShipmentDocument.rdlc';
            Caption = 'Inventory Shipment Document (RDLC)';
            Summary = 'Print-ready A4 layout, used by default for Report Selection - Inventory.';
        }

    }

    trigger OnPreReport()
    begin
        CompanyInfo.Get();
        CompanyInfo.CalcFields(Picture);
        Dim1Lbl := Header.FieldCaption("Shortcut Dimension 1 Code");
        Dim2Lbl := Header.FieldCaption("Shortcut Dimension 2 Code");
        PrintedByTxt := StrSubstNo(PrintedByFmtLbl, UserId(),
            Format(CurrentDateTime(), 0, '<Day,2>/<Month,2>/<Year4> <Hours24,2>:<Minutes,2>'));
    end;

    var
        CompanyInfo: Record "Company Information";
        Location: Record Location;
        LocationName: Text;
        PostingDateTxt: Text;
        DocumentDateTxt: Text;
        PrintedByTxt: Text;
        Dim1Lbl: Text;
        Dim2Lbl: Text;
        TotalQty: Decimal;
        TotalAmount: Decimal;
        TitleLbl: Label 'INVENTORY SHIPMENT';
        DocNoLbl: Label 'Shipment No.';
        LocationLbl: Label 'Location';
        PostingDateLbl: Label 'Posting Date';
        DocumentDateLbl: Label 'Document Date';
        DescriptionLbl: Label 'Description';
        ExtDocNoLbl: Label 'External Doc. No.';
        ItemNoLbl: Label 'Item No.';
        LineDescLbl: Label 'Description';
        UoMLbl: Label 'UoM';
        QtyLbl: Label 'Quantity';
        UnitAmtLbl: Label 'Unit Amount';
        AmtLbl: Label 'Amount';
        TotalLbl: Label 'Total';
        PreparedByLbl: Label 'Prepared by';
        AuthorisedByLbl: Label 'Authorised by';
        ReceivedByLbl: Label 'Received by';
        PageLbl: Label 'Page';
        PrintedByFmtLbl: Label 'Printed by %1 on %2';
}
