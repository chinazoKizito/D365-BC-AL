report 50130 "Inventory Receipt Document"
{
    UsageCategory = ReportsAndAnalysis;
    ApplicationArea = All;
    DefaultRenderingLayout = RDLC;

    dataset
    {
        dataitem(Header; "Invt. Document Header")
        {
            DataItemTableView = sorting("Document Type", "No.") where("Document Type" = const(Receipt));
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

            // Captions (Kept as columns so RDLC, Wold and Excel all share them)
            column(TitleLb1; TitleLb1) { }
            column(DocNoLb1; DocNoLb1) { }
            column(LocationLb1; LocationLb1) { }
            column(PostingDateLb1; PostingDateLb1) { }
            column(DocumentDateLb1; DocumentDateLb1) { }
            column(DescriptionLb1; DescriptionLb1) { }
            column(ExtDocNoLb1; ExtDocNoLb1) { }
            column(Dim1Lbl; Dim1Lbl) { }
            column(Dim2Lb1; Dim2Lb1) { }
            column(ItemNoLB1; ItemNoLB1) { }
            column(LineDescLb1; LineDescLb1) { }
            column(UoMLb1; UoMLb1) { }
            column(QtyLb1; QtyLb1) { }
            column(UnitAmtLb1; UnitAmtLb1) { }
            column(AmtLb1; AmtLb1) { }
            column(TotalLb1; TotalLb1) { }
            column(PreparedByLb1; PreparedByLb1) { }
            column(AuthorisedByLb1; AuthorisedByLb1) { }
            column(RecievedByLb1; RecievedByLb1) { }
            column(PageLb1; PageLb1) { }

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
                column(lineAmount; Amount) { }
            }

            trigger OnAfterGetRecord()
            var
                InvtDocLine: Record "Invt. Document Line";
            begin
                LocationName := '';
                if "Location Code" <> '' then
                    if Location.Get("Location Code") then
                        LocationName := Location.Name;

                PostingDateTxt := Format("Posting Date", 0, '<Day, 2>/<Month,2>/<Year4>');
                DocumentDateTxt := Format("Document Date", 0, '<Day, 2>/<Month,2>/<Year4>');

                TotalQty := 0;
                TotalAmount := 0;
                InvtDocLine.setRange("Document Type", "Document Type");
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
            LayoutFile = 'src/Reports/Layouts/InventoryReceiptDocument.rdlc';
            Caption = 'Inventory Receipt Document (RDLC)';
            Summary = 'Print-ready A4 RDLC layout.';
        }
    }

    trigger OnPreReport()
    begin
        CompanyInfo.Get();
        CompanyInfo.CalcFields(Picture);
        Dim1Lbl := Header.FieldCaption("Shortcut Dimension 1 Code");
        Dim2Lb1 := Header.FieldCaption("Shortcut Dimension 2 Code");
        PrintedByTxt := StrSubstNo(PrintedByFmtLb1, UserId(), Format(CurrentDateTime(), 0, '<Day,2>/<Month,2>/<Year4> <Hours24,2>:<Minutes,2>'));
    end;

    var
        CompanyInfo: Record "Company Information";
        Location: Record Location;
        LocationName: Text;
        PostingDateTxt: Text;
        DocumentDateTxt: Text;
        PrintedByTxt: Text;
        Dim1Lbl: Text;
        Dim2Lb1: Text;
        TotalQty: Decimal;
        TotalAmount: Decimal;
        TitleLb1: Label 'INVENTORY RECEIPT';
        DocNoLb1: Label 'Reciept No.';
        LocationLb1: Label 'Location';
        PostingDateLb1: Label 'Posting Date';
        DocumentDateLb1: Label 'Document Date';
        DescriptionLb1: Label 'Description';
        ExtDocNoLb1: Label 'External Doc. No.';
        ItemNoLB1: Label 'Item No.';
        LineDescLb1: Label 'Description';
        UoMLb1: Label 'UoM';
        QtyLb1: Label 'Quantity';
        UnitAmtLb1: Label 'Unit Amount';
        AmtLb1: Label 'Amount';
        TotalLb1: Label 'Total';
        PreparedByLb1: Label 'Prepared by';
        AuthorisedByLb1: Label 'Authorised by';
        RecievedByLb1: Label 'Recieved by';
        PageLb1: Label 'Page';
        PrintedByFmtLb1: Label 'Printed by %1 on %2';
}