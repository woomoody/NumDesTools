namespace NumDesTools.Activity;

/// <summary>Lua helpers used only by a generated validation task; no process-wide data caches.</summary>
internal static class ActivityValidationLua
{
    internal const string FilteredRows = """
        -- Raw lookups do not synthesize missing rows through __index. Numeric and string
        -- keys are distinct, and numeric keys must have exactly the original tostring ID.
        local function _filteredRows(t)
            -- A protected metatable may hide __pairs entirely. A plain top-level
            -- table can also have keys with their own __tostring; lookup cannot discover
            -- those from the ID text. Check key types without converting/reading rows.
            local legacy = getmetatable(t) ~= nil
            if not legacy then
                local scalarMetatable = getmetatable(0) ~= nil or getmetatable(false) ~= nil
                -- Strings normally have a standard metatable. If its real identity is
                -- hidden or cannot be inspected, prefer the compatible traversal.
                local inspect = type(debug) == 'table' and debug.getmetatable
                local stringMt = type(inspect) == 'function' and inspect('')
                local ordinaryStrings = type(inspect) == 'function' and
                    (stringMt == nil or rawget(stringMt, '__tostring') == nil)
                for k in next, t do
                    local kind = type(k)
                    if scalarMetatable or
                        (kind ~= 'number' and kind ~= 'string' and kind ~= 'boolean') or
                        (kind == 'string' and not ordinaryStrings) then
                        legacy = true
                        break
                    end
                end
            end
            if legacy then
                local iter, state, cursor = pairs(t)
                return function()
                    while true do
                        local k, v = iter(state, cursor)
                        cursor = k
                        if k == nil then return end
                        if _shouldCheck(k) then return k, v end
                    end
                end
            end
            local selected, count = {}, 0
            local function add(k, text)
                if k ~= nil and tostring(k) == text and selected[k] == nil then
                    local row = rawget(t, k)
                    if row ~= nil then selected[k] = row; count = count + 1 end
                end
            end
            for text in pairs(_filter) do
                add(text, text)
                local n = tonumber(text)
                if n then add(math.tointeger(n) or n, text) end
                if text == 'true' then add(true, text)
                elseif text == 'false' then add(false, text) end
            end
            if count < 2 then return next, selected, nil end
            -- Lua hash traversal order is not derivable from an arbitrary sparse key.
            -- Retain the legacy row/error order for ambiguous multi-key selections;
            -- only keys are walked, never every row's filter/validation logic.
            local cursor = nil
            return function()
                while count > 0 do
                    local k = next(t, cursor)
                    cursor = k
                    if k == nil then return end
                    if selected[k] ~= nil then
                        count = count - 1
                        return k, selected[k]
                    end
                end
            end
        end
        """;

    internal const string LandmarkPrefixes = """
        -- Collect only prefixes reachable by this ID/hierarchy batch. Trie terminals share
        -- one key list per distinct activity prefix (repeated clients must still emit errors).
        local _landmarkTrie, _landmarkByPrefix = {}, {}
        local function _rememberLandmarkPrefix(id, client)
            if type(client) ~= 'table' or client.type ~= 2 then return end
            local aid = client.activityID or id
            if type(Tables.LteData) ~= 'table' or not Tables.LteData[aid] then return end
            local text = tostring(aid)
            if _landmarkByPrefix[text] then return end
            local rows, node = {}, _landmarkTrie
            _landmarkByPrefix[text] = rows
            for i=1,#text do
                local c = string.sub(text,i,i)
                if not node[c] then node[c] = {} end
                node = node[c]
            end
            node.rows = rows
        end
        for _, id in ipairs(_ids) do
            local clients = Tables.ActivityClientData
            if type(clients) == 'table' then _rememberLandmarkPrefix(id, clients[id]) end
            local groups = Tables.ActivityClientHierarchyGroupData
            local group = type(groups) == 'table' and groups[id]
            if type(group) == 'table' and type(group.hierarchyActivityIDs) == 'table' then
                for _, hid in ipairs(group.hierarchyActivityIDs) do
                    local hierarchy = Tables.ActivityClientHierarchyData
                    local h = type(hierarchy) == 'table' and hierarchy[hid]
                    if type(h) == 'table' and h.activityIds and type(clients) == 'table' then
                        _rememberLandmarkPrefix(h.activityIds, clients[h.activityIds])
                    end
                end
            end
        end
        local _landmarksBuilt = false
        local function _landmarksFor(prefix)
            -- __pairs may yield virtual rows (or repeat a key with different values).
            -- Protected metatables can hide it, so preserve the legacy iterator on any
            -- metatable instead of caching keys and then re-reading the original table.
            local landmarks = Tables.LandmarkBuilding
            if getmetatable(landmarks) ~= nil then return pairs(landmarks) end
            if not _landmarksBuilt then
                _landmarksBuilt = true
                for id, row in pairs(Tables.LandmarkBuilding) do
                    if type(row) == 'table' then
                        local text, node = tostring(id), _landmarkTrie
                        for i=1,#text do
                            node = node[string.sub(text,i,i)]
                            if not node then break end
                            if node.rows then node.rows[#node.rows+1] = id end
                        end
                    end
                end
            end
            local rows, i = _landmarkByPrefix[prefix] or {}, 0
            return function()
                i = i + 1
                local id = rows[i]
                if id ~= nil then return id, rawget(landmarks, id) end
            end
        end
        """;
}
