let
    Source = Csv.Document(
        File.Contents("D:\\zomato-dashboard\\Zomato  Order Data.xlsx - Customer.csv"),
        [Delimiter=",", Columns=5, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Types" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"Customer_id",    type text},
        {"Customer_name",  type text},
        {"City",           type text},
        {"Signup_Time",    type date},
        {"Acquisition_channel", type text}
    })
in
    #"Changed Types"