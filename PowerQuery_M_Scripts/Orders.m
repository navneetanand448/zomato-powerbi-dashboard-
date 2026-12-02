let
    Source = Csv.Document(
        File.Contents("D:\\zomato-dashboard\\Zomato  Order Data.xlsx - Orders.csv"),
        [Delimiter=",", Columns=9, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Types" = Table.TransformColumnTypes(#"Promoted Headers",{
        {"order_id",         type text},
        {"customer_id",      type text},
        {"restaurant_id",    type text},
        {"order_timestamp",  type datetime},
        {"order_amount",     type number},
        {"discount_amount",  type number},
        {"delivery_fee",     type number},
        {"payment_mode",     type text},
        {"order_status",     type text}
    })
in
    #"Changed Types"