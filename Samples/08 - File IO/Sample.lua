
-- WRITING FILE
f = io.open("test.lua", "w")
															--io.output(f)
f:write("-- File Content --") --io.write("-- File Content --")
f:close()											--io.close(f)

-- READING FILE
f = io.open("test.lua", "r")
															--io.input(f)
l=f:read()										--l=io.read()
f:close()											--io.close(f)

-- RETURN CONTENT
return l