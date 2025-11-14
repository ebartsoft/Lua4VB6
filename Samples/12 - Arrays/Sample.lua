o = {}
o.Field1 = "Hello"
o["Field2"] = true
o[10] = 1234.567
table.insert(o, "Item 1")
table.insert(o, "Item 2")
return tostring(o)