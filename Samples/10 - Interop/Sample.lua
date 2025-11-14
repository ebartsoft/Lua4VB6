
function createObject ()
	return {
		object       = createVBObject("Class1");
		helloFromVB  = callVBFunction;
		helloFromLua = function (self, m)
			print(m.." from Lua");
		end
	}
end

local e = createObject()
e:helloFromLua("hi")
e:helloFromVB("hi")

return tostring(e)
