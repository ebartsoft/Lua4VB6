GlobalObject = {}
GlobalObject.Field1 = nil
GlobalObject.Field2 = true
GlobalObject.Field3 = 1234.567
GlobalObject.Field4 = 'Hi'
GlobalObject.Field5 = function() end
GlobalObject.Field6 = {Hello = 'Hello'}
return tostring(GlobalObject)