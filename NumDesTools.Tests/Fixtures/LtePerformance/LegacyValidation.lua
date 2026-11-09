_validation_errors = {}

local function _err(tbl, id, field, msg)
    table.insert(_validation_errors, tbl.."|"..tostring(id).."|"..field.."|"..msg)
end

local _filter = {["1"]=true,["12"]=true,["77"]=true,}
local function _shouldCheck(id) return _filter[tostring(id)] == true end

-- 所有配置表的顶层局部引用（必须在校验块之外声明，以保证跨块可见）
local _t_ActivityClientData = Tables.ActivityClientData
if _t_ActivityClientData == nil then
    table.insert(_validation_errors, "ActivityClientData||_load|ERR_TABLE_NOT_LOADED")
end
local _t_Target = Tables.Target
if _t_Target == nil then
    table.insert(_validation_errors, "Target||_load|ERR_TABLE_NOT_LOADED")
end
local _t_Missing = Tables.Missing
if _t_Missing == nil then
    table.insert(_validation_errors, "Missing||_load|ERR_TABLE_NOT_LOADED")
end

-- ════ 校验：ActivityClientData () ════
if type(_t_ActivityClientData) == "table" then
    for _id, _row in pairs(_t_ActivityClientData) do
        if not _shouldCheck(_id) then goto _next__t_ActivityClientData end

        -- [id] required: 
        if _id == nil or tostring(_id) == "" then
            _err("ActivityClientData", _id, "id", "ERR_REQUIRED")
        else
            if type(_id) ~= "number" then
                _err("ActivityClientData", _id, "id",
                    "ERR_TYPE:number:"..type(_id))
            end
        end

        -- [name] required: 
        if _row.name == nil or tostring(_row.name) == "" then
            _err("ActivityClientData", _id, "name", "ERR_REQUIRED")
        else
            if type(_row.name) ~= "string" then
                _err("ActivityClientData", _id, "name",
                    "ERR_TYPE:string:"..type(_row.name))
            end
        end

        -- [ref]: 
        if _row.ref ~= nil and tostring(_row.ref) ~= "" then
            if type(_row.ref) ~= "number" then
                _err("ActivityClientData", _id, "ref",
                    "ERR_TYPE:number:"..type(_row.ref))
            end
            local _refKey = tonumber(_row.ref) or _row.ref
            if _refKey ~= 0 and (_t_Target == nil or _t_Target[_refKey] == nil) then
                _err("ActivityClientData", _id, "ref",
                    "ERR_REF:Tables.Target:"..tostring(_row.ref))
            end
        end

        ::_next__t_ActivityClientData::
    end
end

-- ════ 校验：Target () ════
if type(_t_Target) == "table" then
    for _id, _row in pairs(_t_Target) do
        if not _shouldCheck(_id) then goto _next__t_Target end

        ::_next__t_Target::
    end
end

-- ════ 校验：Missing () ════
if type(_t_Missing) == "table" then
    for _id, _row in pairs(_t_Missing) do
        if not _shouldCheck(_id) then goto _next__t_Missing end

        ::_next__t_Missing::
    end
end

