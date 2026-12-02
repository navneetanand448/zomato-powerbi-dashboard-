let
    Source = Csv.Document(
        File.Contents("D:\\zomato-dashboard\\Zomato  Order Data.xlsx - Restaurants.csv"),
        [Delimiter=",", Columns=5, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Types" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"restaurant_id",   type text},
        {"restaurant_name", type text},
        {"cuisine",         type text},
        {"city",            type text},
        {"avg_rating",      type number}
    })
in
    #"Changed Types"