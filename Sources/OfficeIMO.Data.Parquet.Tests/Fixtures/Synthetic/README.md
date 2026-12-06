`legacy-list.parquet` encodes one INT32 column at the path
`outer.entry.items`. The optional outer group is annotated LIST, its sole
child is a repeated struct named `entry`, and the struct's sole child is the
repeated primitive `items`. Apache's third legacy LIST rule preserves the
struct. The v1 page has repetition levels `0, 0, 0, 2, 1`, definition levels
`0, 1, 3, 3, 2` and physical values `1, 2`.
