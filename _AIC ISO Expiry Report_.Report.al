report 50124 "AIC ISO Expiry Report"
{
    UsageCategory = ReportsAndAnalysis;
    ApplicationArea = All;
    DefaultLayout = Excel;
    ExcelLayout = 'MonthlyVendorReport.xlsx';

    dataset
    {
        dataitem(Vendor; Vendor)
        {
            RequestFilterFields = "No.", Name, "Country/Region Code";

            column(No_; "No.")
            {
            }
            column(Name; Name)
            {
            }
            /*
                        column(Address; Address) { }
                        column(City; City) { }
                        column(Post_Code; "Post Code") { }
                        column(County; County) { }
            */
            column(Country_Region_Code; "Country/Region Code")
            {
            }
            column(Vendor_NA; Vendor_NA)
            {
            }
            column(ISO_Cert_Expiry; ISO_Cert_Expiry)
            {
            }
            column(Last_Receipt_Date; LastReceiptDate)
            {
            }
            trigger OnAfterGetRecord()
            var
                PurchRcptLine: Record "Purch. Rcpt. Line";
            begin
                LastReceiptDate:=0D;
                PurchRcptLine.SetRange("Buy-from Vendor No.", "No.");
                PurchRcptLine.SetFilter("Posting Date", '>=%1', CalcDate('<-12M>', AsOfDate));
                if PurchRcptLine.FindLast()then LastReceiptDate:=PurchRcptLine."Posting Date";
                if(Vendor_NA) or (ISO_Cert_Expiry > AsOfDate) or (LastReceiptDate = 0D)then CurrReport.Skip();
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
                    field(AsOfDate; AsOfDate)
                    {
                        ApplicationArea = All;
                        Caption = 'As of Date';
                        ToolTip = 'Specifies the date to use for calculating the 12-month period';

                        trigger OnValidate()
                        begin
                            if AsOfDate = 0D then AsOfDate:=Today;
                        end;
                    }
                    field(VendorNoFilter; VendorNoFilter)
                    {
                        ApplicationArea = All;
                        Caption = 'Vendor No. Filter';
                        ToolTip = 'Specifies a filter on the vendor number';
                    }
                    field(CountryRegionCodeFilter; CountryRegionCodeFilter)
                    {
                        ApplicationArea = All;
                        Caption = 'Country/Region Code Filter';
                        ToolTip = 'Specifies a filter on the country/region code';
                    }
                }
            }
        }
        trigger OnOpenPage()
        begin
            if AsOfDate = 0D then AsOfDate:=Today;
        end;
    }
    var AsOfDate: Date;
    LastReceiptDate: Date;
    VendorNoFilter: Text;
    CountryRegionCodeFilter: Text;
    trigger OnPreReport()
    begin
        if AsOfDate = 0D then AsOfDate:=Today;
        Vendor.SetFilter("No.", VendorNoFilter);
        Vendor.SetFilter("Country/Region Code", CountryRegionCodeFilter);
    end;
}
