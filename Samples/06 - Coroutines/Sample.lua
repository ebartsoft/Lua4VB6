-- https://www.lua.org/pil/9.1.html

local function thread()
  for i=1,4 do
    print("co", i)
    coroutine.yield()
  end
end

local co = coroutine.create(thread)
coroutine.resume(co)        --> co   1
print(coroutine.status(co)) --> suspended
coroutine.resume(co)        --> co   2
coroutine.resume(co)        --> co   3
coroutine.resume(co)        --> co   4
coroutine.resume(co)        --> prints nothing
print(coroutine.resume(co)) --> false   cannot resume dead coroutine
return tostring(co)         --> thread: 0xXXXXXXXX