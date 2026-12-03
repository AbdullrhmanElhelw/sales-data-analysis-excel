section Section1;

shared Branchs = let
    Source = Excel.Workbook(File.Contents(FolderPath & "Branches.xlsx"), null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Selected Columns" = Table.SelectColumns(#"Promoted Headers", {"BranchID", "BranchName", "City", "Manager"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Selected Columns",{{"BranchID", Int64.Type}, {"BranchName", type text}, {"City", type text}, {"Manager", type text}}),
    #"Filtered NonNull" = Table.SelectRows(#"Changed Type", each [BranchID] <> null),
    #"Removed Duplicates" = Table.Distinct(#"Filtered NonNull", {"BranchID"}),
    #"Trimmed Text" = Table.TransformColumns(#"Removed Duplicates",{{"City", Text.Trim, type text}, {"BranchName", Text.Trim, type text}, {"Manager", Text.Trim, type text}}),
    #"Cleaned Text" = Table.TransformColumns(#"Trimmed Text",{{"City", Text.Clean, type text}, {"BranchName", Text.Clean, type text}, {"Manager", Text.Clean, type text}}),
    #"Proper Text" = Table.TransformColumns(#"Cleaned Text",{{"City", Text.Proper, type text}, {"BranchName", Text.Proper, type text}, {"Manager", Text.Proper, type text}})
in
    #"Proper Text";

shared Brands = let
    Source = Excel.Workbook(File.Contents(FolderPath & "Brands.xlsx"), null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Selected Columns" = Table.SelectColumns(#"Promoted Headers", {"BrandID", "BrandName", "CountryOfOrigin"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Selected Columns",{{"BrandID", Int64.Type}, {"BrandName", type text}, {"CountryOfOrigin", type text}}),
    #"Filtered NonNull" = Table.SelectRows(#"Changed Type", each [BrandID] <> null),
    #"Removed Duplicates" = Table.Distinct(#"Filtered NonNull", {"BrandID"}),
    #"Trimmed Text" = Table.TransformColumns(#"Removed Duplicates",{{"CountryOfOrigin", Text.Trim, type text}, {"BrandName", Text.Trim, type text}}),
    #"Cleaned Text" = Table.TransformColumns(#"Trimmed Text",{{"CountryOfOrigin", Text.Clean, type text}, {"BrandName", Text.Clean, type text}}),
    #"Proper Text" = Table.TransformColumns(#"Cleaned Text",{{"CountryOfOrigin", Text.Proper, type text}, {"BrandName", Text.Proper, type text}})
in
    #"Proper Text";

shared Customers = let
    Source = Excel.Workbook(File.Contents(FolderPath & "Customers.xlsx"), null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Selected Columns" = Table.SelectColumns(#"Promoted Headers", {"CustomerID", "CustomerName;Email", "City", "Country"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Selected Columns",{{"CustomerID", Int64.Type}, {"CustomerName;Email", type text}, {"City", type text}, {"Country", type text}}),
    #"Filtered NonNull" = Table.SelectRows(#"Changed Type", each [CustomerID] <> null),
    #"Removed Duplicates" = Table.Distinct(#"Filtered NonNull", {"CustomerID"}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Removed Duplicates", "CustomerName;Email", Splitter.SplitTextByDelimiter(";", QuoteStyle.Csv), {"Name", "Email"}),
    #"Changed Type1" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{"Name", type text}, {"Email", type text}}),
    #"Filled Down" = Table.FillDown(#"Changed Type1",{"Country"}),
    #"Cleaned Text" = Table.TransformColumns(#"Filled Down",{{"Name", each Text.Proper(Text.Clean(Text.Trim(_))), type text}, {"Email", each Text.Clean(Text.Trim(_)), type text}, {"City", each Text.Proper(Text.Clean(Text.Trim(_))), type text}, {"Country", each Text.Proper(Text.Clean(Text.Trim(_))), type text}})
in
    #"Cleaned Text";

shared PaymentMethods = let
    Source = Excel.Workbook(File.Contents(FolderPath & "PaymentMethods.xlsx"), null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Selected Columns" = Table.SelectColumns(#"Promoted Headers", {"PaymentID", "PaymentMethod"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Selected Columns",{{"PaymentID", Int64.Type}, {"PaymentMethod", type text}}),
    #"Filtered NonNull" = Table.SelectRows(#"Changed Type", each [PaymentID] <> null),
    #"Removed Duplicates" = Table.Distinct(#"Filtered NonNull", {"PaymentID"}),
    #"Proper Text" = Table.TransformColumns(#"Removed Duplicates",{{"PaymentMethod", each Text.Proper(Text.Clean(Text.Trim(_))), type text}}),
    #"Fixed PayPal" = Table.ReplaceValue(#"Proper Text", "Paypal", "PayPal", Replacer.ReplaceValue, {"PaymentMethod"})
in
    #"Fixed PayPal";

shared Products = let
    Source = Excel.Workbook(File.Contents(FolderPath & "Products.xlsx"), null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Selected Columns" = Table.SelectColumns(#"Promoted Headers", {"ProductID", "ProductName", "Category", "Brand", "Price"}),
    #"Changed Type" = Table.TransformColumnTypes(#"Selected Columns",{{"ProductID", Int64.Type}, {"ProductName", type text}, {"Category", type text}, {"Brand", type text}, {"Price", type number}}),
    #"Filtered NonNull" = Table.SelectRows(#"Changed Type", each [ProductID] <> null),
    #"Removed Duplicates" = Table.Distinct(#"Filtered NonNull", {"ProductID"}),
    #"Replaced Errors" = Table.ReplaceErrorValues(#"Removed Duplicates", {{"Price", 0}}),
    #"Filled Down" = Table.FillDown(#"Replaced Errors",{"Category"}),
    #"Cleaned Text" = Table.TransformColumns(#"Filled Down",{{"ProductName", each Text.Proper(Text.Clean(Text.Trim(_))), type text}, {"Category", each Text.Proper(Text.Clean(Text.Trim(_))), type text}, {"Brand", each Text.Proper(Text.Clean(Text.Trim(_))), type text}})
in
    #"Cleaned Text";

shared #"2023" = let
    Source = Excel.Workbook(File.Contents(FolderPath & "Sales 2023.xlsx"), null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Selected Columns" = Table.SelectColumns(#"Promoted Headers", {"SaleID", "CustomerID", "ProductID", "BranchID", "Date", "Quantity", "TotalAmount", "PaymentMethod"}),
    #"Filtered NonNull" = Table.SelectRows(#"Selected Columns", each [SaleID] <> null),
    #"Changed Type" = Table.TransformColumnTypes(#"Filtered NonNull",{{"SaleID", Int64.Type}, {"CustomerID", Int64.Type}, {"ProductID", Int64.Type}, {"BranchID", Int64.Type}, {"Date", type date}, {"Quantity", Int64.Type}, {"TotalAmount", type number}, {"PaymentMethod", type text}}),
    #"Removed Date Errors" = Table.RemoveRowsWithErrors(#"Changed Type", {"Date"}),
    #"Replaced Qty Errors" = Table.ReplaceErrorValues(#"Removed Date Errors", {{"Quantity", 0}}),
    #"Cleaned Text" = Table.TransformColumns(#"Replaced Qty Errors",{{"PaymentMethod", each Text.Proper(Text.Clean(Text.Trim(_))), type text}}),
    #"Fixed PayPal" = Table.ReplaceValue(#"Cleaned Text", "Paypal", "PayPal", Replacer.ReplaceValue, {"PaymentMethod"}),
    #"Added Custom" = Table.AddColumn(#"Fixed PayPal", "Source", each 2023, Int64.Type)
in
    #"Added Custom";

shared #"2024" = let
    Source = Excel.Workbook(File.Contents(FolderPath & "Sales 2024.xlsx"), null, true),
    Sheet1_Sheet = Source{[Item="Sheet1",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sheet1_Sheet, [PromoteAllScalars=true]),
    #"Selected Columns" = Table.SelectColumns(#"Promoted Headers", {"SaleID", "CustomerID", "ProductID", "BranchID", "Date", "Quantity", "TotalAmount", "PaymentMethod"}),
    #"Filtered NonNull" = Table.SelectRows(#"Selected Columns", each [SaleID] <> null),
    #"Changed Type" = Table.TransformColumnTypes(#"Filtered NonNull",{{"SaleID", Int64.Type}, {"CustomerID", Int64.Type}, {"ProductID", Int64.Type}, {"BranchID", Int64.Type}, {"Date", type date}, {"Quantity", Int64.Type}, {"TotalAmount", type number}, {"PaymentMethod", type text}}),
    #"Removed Date Errors" = Table.RemoveRowsWithErrors(#"Changed Type", {"Date"}),
    #"Replaced Qty Errors" = Table.ReplaceErrorValues(#"Removed Date Errors", {{"Quantity", 0}}),
    #"Cleaned Text" = Table.TransformColumns(#"Replaced Qty Errors",{{"PaymentMethod", each Text.Proper(Text.Clean(Text.Trim(_))), type text}}),
    #"Fixed PayPal" = Table.ReplaceValue(#"Cleaned Text", "Paypal", "PayPal", Replacer.ReplaceValue, {"PaymentMethod"}),
    #"Added Custom" = Table.AddColumn(#"Fixed PayPal", "Source", each 2024, Int64.Type)
in
    #"Added Custom";

shared Sales = let
    Source = Table.Combine({#"2024", #"2023"}),
    #"Removed Duplicates" = Table.Distinct(Source, {"SaleID"}),
    #"Added InvoiceTier" = Table.AddColumn(#"Removed Duplicates", "InvoiceTier", each if [TotalAmount] < 500 then "Low" else if [TotalAmount] < 1000 then "Medium" else "High", type text)
in
    #"Added InvoiceTier";

shared FolderPath = "C:\Users\Abdullrhman Elhelw\.gemini\antigravity\scratch\sales-data-analysis-excel\data\raw\" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true];