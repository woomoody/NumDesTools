local _errs = _validation_errors
local function _e(tbl, id, field, msg)
    table.insert(_errs, tbl..'|'..tostring(id)..'|'..field..'|'..msg)
end

local _typeMap = {}


local _ids = {1,12,77,}


local _tlog = _trace_log
local function _tl(msg)
    if #_tlog < 200 then table.insert(_tlog, msg)
    elseif #_tlog == 200 then table.insert(_tlog, '... (trace truncated at 200 entries)') end
end

local function _checkPrefab(tblName, rowId, bundle, asset)
    if not bundle or bundle == '' then
        _e(tblName, rowId, 'bundleName', 'ERR_REQUIRED')
    elseif not asset or asset == '' then
        _e(tblName, rowId, 'assetName', 'ERR_REQUIRED')
    elseif not _cs_file_exists(_cs_code_root, bundle, asset) then
        _e(tblName, rowId, 'assetName', 'ERR_SCENE_MISSING:'..tostring(rowId)..':'..tostring(asset))
    end
end

local _bombRefFields = {'bombType3Target','bombType3IceBlock','bombType4Target','bombType5Target'}

local function _checkMapData(srcTable, srcId, mapId)
    local _mapData = Tables.MapDataProto and Tables.MapDataProto[mapId]
    if not _mapData then
        _e(srcTable, srcId, 'mapData', 'ERR_REF:Tables.MapDataProto:'..tostring(mapId))
        return
    end
    _checkPrefab('MapDataProto', mapId, _mapData.bundleName, _mapData.assetName)
    if _mapData.bundleName and _mapData.bundleName ~= '' and
       _mapData.assetName  and _mapData.assetName  ~= '' and
       _cs_file_exists(_cs_code_root, _mapData.bundleName, _mapData.assetName) then
        _tl('  [OK] scene prefab: mapId='..tostring(mapId)..' asset='..tostring(_mapData.assetName))
    end
end

local function _checkClientData(actId, actData)
    if not actData.type then
        _e('ActivityClientData', actId, 'type', 'ERR_REQUIRED')
        return
    end
    local _typeEntry = _typeMap[actData.type]
    if _typeEntry then
        local _lookupKey = actData[_typeEntry.lf] or actId
        local _sub = _typeEntry.tbl and _typeEntry.tbl[_lookupKey]
        if not _sub then
            _e('ActivityClientData', actId, 'activityID',
                'ERR_REF:'.._typeEntry.name..'_BY_TYPE:'..tostring(_lookupKey))
        else
            _tl('  [OK] sub-table: type='..tostring(actData.type)..' subId='..tostring(_lookupKey))
            local _deepCheck = _subCheckFuncs and _subCheckFuncs[actData.type]
            if _deepCheck then _deepCheck(actId, _lookupKey, _sub) end
        end
    end
    if actData.type == 2 then
        local _activityID = actData.activityID or actId
        local _lte = Tables.LteData and Tables.LteData[_activityID]
        if not _lte then
            _e('LteData', actId, 'id', 'ERR_REF:Tables.LteData:'..tostring(_activityID))
        else
            _tl('  [OK] LteData['..tostring(_activityID)..'] bpData='..tostring(_lte.bpData or 0))
            -- IconIdMappingTableName / ElementPrefabMappingTableName: 若非空则验证对应 lua.txt 存在
            if _lte.IconIdMappingTableName and _lte.IconIdMappingTableName ~= '' then
                local _iconTbl = Tables[_lte.IconIdMappingTableName]
                if not _iconTbl then
                    _e('LteData', _activityID, 'IconIdMappingTableName',
                        'ERR_REF:Tables.'..tostring(_lte.IconIdMappingTableName)..':0')
                else
                    _tl('  [OK] IconIdMapping: '.._lte.IconIdMappingTableName)
                end
            end
            if _lte.ElementPrefabMappingTableName and _lte.ElementPrefabMappingTableName ~= '' then
                local _elemTbl = Tables[_lte.ElementPrefabMappingTableName]
                if not _elemTbl then
                    _e('LteData', _activityID, 'ElementPrefabMappingTableName',
                        'ERR_REF:Tables.'..tostring(_lte.ElementPrefabMappingTableName)..':0')
                else
                    _tl('  [OK] ElementPrefabMapping: '.._lte.ElementPrefabMappingTableName)
                end
            end
            if _lte.mapData and _lte.mapData ~= 0 then
                _checkMapData('LteData', _activityID, _lte.mapData)
            end
            if type(_lte.mapIdList) == 'table' then
                for _, _mid in ipairs(_lte.mapIdList) do
                    _checkMapData('LteData', _activityID, _mid)
                end
            end
            -- lteType==2: mapIdList entries must exist in LteMultiScenarioData
            if _lte.lteType == 2 and type(_lte.mapIdList) == 'table' then
                for _, _mid in ipairs(_lte.mapIdList) do
                    if _mid ~= 0 and (Tables.LteMultiScenarioData == nil or Tables.LteMultiScenarioData[_mid] == nil) then
                        _e('LteMultiScenarioData', _activityID, 'mapIdList',
                            'ERR_REF:Tables.LteMultiScenarioData:'..tostring(_mid))
                    end
                end
            end
            -- ── Item 子系统完整验证 ──
            local _actId_s   = tostring(_activityID)
            -- 分表：遍历本期新增数据用
            local _itemTbl        = Tables['Item_'.._actId_s]
            local _mergeTbl       = Tables['ItemMerge_'.._actId_s]
            local _buildTbl       = Tables['ItemBuild_'.._actId_s]
            local _spawnTbl       = Tables['ItemSpawn_'.._actId_s]
            local _adsorbTbl      = Tables['ItemAdsorb_'.._actId_s]
            local _exploitDetailTbl = Tables['ExploitationDetail_'.._actId_s]
            -- 全局总表：所有跨表引用的 ID 存在性检查必须查总表（包含历史期数据）
            local _gItem          = Tables.Item
            local _gMerge         = Tables.ItemMerge
            local _gBuild         = Tables.ItemBuild
            local _gSpawn         = Tables.ItemSpawn
            local _gBomb          = Tables.ItemBomb
            local _gBpScore       = Tables.BpMergeScore
            local _gExploitDetail = Tables.ExploitationDetail
            local _gDrop          = Tables.Drop
            local _gIcon          = Tables.Icon
            local _gType          = Tables.Type
            -- 模版表中明确不需要 Icon 的物品类型（兑-产/兑-产-障碍无 Icon 行）
            -- 由于 lua 无法在运行时区分这两类，对 Icon 缺失统一降级为 WARNING
            local function _warnMissingIcon(tblName, iid)
                _tl('  [WARN] '..tblName..'['..tostring(iid)..'] 在 Icon 总表中无对应行（兑-产类可忽略）')
            end

            if _itemTbl then
                local _itemCnt = 0
                for _iid, _item in pairs(_itemTbl) do
                    if type(_item) ~= 'table' then goto _item_next end
                    _itemCnt = _itemCnt + 1
                    _checkPrefab('Item_'.._actId_s, _iid, _item.bundleName, _item.assetName)
                    if _gIcon and _gIcon[_iid] == nil then
                        _warnMissingIcon('Item_'.._actId_s, _iid)
                    end
                    if _gType and _gType[_iid] == nil then
                        _e('Item_'.._actId_s, _iid, 'id(Type)', 'ERR_REF:Type:'..tostring(_iid))
                    end
                    if _item.item_merge and _item.item_merge ~= 0 then
                        if _gMerge == nil or _gMerge[_item.item_merge] == nil then
                            _e('Item_'.._actId_s, _iid, 'item_merge',
                                'ERR_REF:ItemMerge:'..tostring(_item.item_merge))
                        end
                    end
                    if _item.item_build and _item.item_build ~= 0 then
                        if _gBuild == nil or _gBuild[_item.item_build] == nil then
                            _e('Item_'.._actId_s, _iid, 'item_build',
                                'ERR_REF:ItemBuild:'..tostring(_item.item_build))
                        end
                    end
                    if _item.item_bomb and _item.item_bomb ~= 0 then
                        if _gBomb == nil or _gBomb[_item.item_bomb] == nil then
                            _e('Item_'.._actId_s, _iid, 'item_bomb',
                                'ERR_REF:ItemBomb:'..tostring(_item.item_bomb))
                        end
                    end
                    if _item.exploitation_id and _item.exploitation_id ~= 0 then
                        if _gExploitDetail == nil or _gExploitDetail[_item.exploitation_id] == nil then
                            _e('Item_'.._actId_s, _iid, 'exploitation_id',
                                'ERR_REF:ExploitationDetail:'..tostring(_item.exploitation_id))
                        end
                    end
                    if type(_item.item_spawn) == 'table' then
                        for _, _sid in ipairs(_item.item_spawn) do
                            if _sid ~= 0 and (_gSpawn == nil or _gSpawn[_sid] == nil) then
                                _e('Item_'.._actId_s, _iid, 'item_spawn',
                                    'ERR_REF:ItemSpawn:'..tostring(_sid))
                            end
                        end
                    end
                    if _item.merge_score_target and _item.merge_score_target ~= 0 then
                        if _gBpScore == nil or _gBpScore[_item.merge_score_target] == nil then
                            _e('Item_'.._actId_s, _iid, 'merge_score_target',
                                'ERR_REF:BpMergeScore:'..tostring(_item.merge_score_target))
                        end
                    end
                    for _, _btf in ipairs(_bombRefFields) do
                        local _btv = _item[_btf]
                        if _btv and _btv ~= 0 and (_gItem == nil or _gItem[_btv] == nil) then
                            _e('Item_'.._actId_s, _iid, _btf,
                                'ERR_REF:Item:'..tostring(_btv))
                        end
                    end
                    ::_item_next::
                end
                _tl('  [OK] Item_'.._actId_s..': '.._itemCnt..' rows')
            end

            -- spwan_id points to Item directly (not ItemSpawn — common mistake)
            if _mergeTbl then
                local _mc = 0
                for _mid, _merge in pairs(_mergeTbl) do
                    if type(_merge) ~= 'table' then goto _merge_next end
                    _mc = _mc + 1
                    if _merge.spwan_id and _merge.spwan_id ~= 0 then
                        if _gItem == nil or _gItem[_merge.spwan_id] == nil then
                            _e('ItemMerge_'.._actId_s, _mid, 'spwan_id',
                                'ERR_REF:Item:'..tostring(_merge.spwan_id))
                        end
                    end
                    ::_merge_next::
                end
                _tl('  [OK] ItemMerge_'.._actId_s..': '.._mc..' rows')
            end

            if _spawnTbl then
                local _sc = 0
                for _sid, _spawn in pairs(_spawnTbl) do
                    if type(_spawn) ~= 'table' then goto _spawn_next end
                    _sc = _sc + 1
                    if _spawn.spawn_id and _spawn.spawn_id ~= 0 then
                        if _gItem == nil or _gItem[_spawn.spawn_id] == nil then
                            _e('ItemSpawn_'.._actId_s, _sid, 'spawn_id',
                                'ERR_REF:Item:'..tostring(_spawn.spawn_id))
                        end
                    end
                    ::_spawn_next::
                end
                _tl('  [OK] ItemSpawn_'.._actId_s..': '.._sc..' rows')
            end

            if _buildTbl then
                local _bc = 0
                for _bid, _build in pairs(_buildTbl) do
                    if type(_build) ~= 'table' then goto _build_next end
                    _bc = _bc + 1
                    if _build.spawn_id and _build.spawn_id ~= 0 then
                        if _gItem == nil or _gItem[_build.spawn_id] == nil then
                            _e('ItemBuild_'.._actId_s, _bid, 'spawn_id',
                                'ERR_REF:Item:'..tostring(_build.spawn_id))
                        end
                    end
                    ::_build_next::
                end
                _tl('  [OK] ItemBuild_'.._actId_s..': '.._bc..' rows')
            end

            if _adsorbTbl then
                local _ac = 0
                for _aid, _adsorb in pairs(_adsorbTbl) do
                    if type(_adsorb) ~= 'table' then goto _adsorb_next end
                    _ac = _ac + 1
                    if type(_adsorb.adsorb) == 'table' then
                        for _, _tgt in ipairs(_adsorb.adsorb) do
                            if _tgt ~= 0 and (_gItem == nil or _gItem[_tgt] == nil) then
                                _e('ItemAdsorb_'.._actId_s, _aid, 'adsorb',
                                    'ERR_REF:Item:'..tostring(_tgt))
                            end
                        end
                    end
                    ::_adsorb_next::
                end
                _tl('  [OK] ItemAdsorb_'.._actId_s..': '.._ac..' rows')
            end

            local _exploitGrpTbl = Tables['ExploitationGroup_'.._actId_s]
            if _exploitGrpTbl then
                local _egc = 0
                for _egid, _eg in pairs(_exploitGrpTbl) do
                    if type(_eg) ~= 'table' then goto _eg_next end
                    _egc = _egc + 1
                    if type(_eg.ExploitationDetail_id) == 'table' then
                        for _, _edid in ipairs(_eg.ExploitationDetail_id) do
                            if _edid ~= 0 and (_gExploitDetail == nil or _gExploitDetail[_edid] == nil) then
                                _e('ExploitationGroup_'.._actId_s, _egid, 'ExploitationDetail_id',
                                    'ERR_REF:ExploitationDetail:'..tostring(_edid))
                            end
                        end
                    end
                    if type(_eg.may_drop) == 'table' then
                        for _, _dropItemId in ipairs(_eg.may_drop) do
                            if _dropItemId ~= 0 and (_gItem == nil or _gItem[_dropItemId] == nil) then
                                _e('ExploitationGroup_'.._actId_s, _egid, 'may_drop',
                                    'ERR_REF:Item:'..tostring(_dropItemId))
                            end
                        end
                    end
                    ::_eg_next::
                end
                _tl('  [OK] ExploitationGroup_'.._actId_s..': '.._egc..' rows')
            end

            if _exploitDetailTbl then
                local _edc = 0
                for _edid, _ed in pairs(_exploitDetailTbl) do
                    if type(_ed) ~= 'table' then goto _ed_next end
                    _edc = _edc + 1
                    if _ed.dorp_id and _ed.dorp_id ~= 0 then
                        if _gDrop == nil or _gDrop[_ed.dorp_id] == nil then
                            _e('ExploitationDetail_'.._actId_s, _edid, 'dorp_id',
                                'ERR_REF:Drop:'..tostring(_ed.dorp_id))
                        end
                    end
                    ::_ed_next::
                end
                _tl('  [OK] ExploitationDetail_'.._actId_s..': '.._edc..' rows')
            end

            -- LandmarkBuilding rows belong to an activity by ID prefix convention (no explicit link field).
            -- bundleName is the parent dir; prefabs live one level deeper — _checkPrefab recurses one level.
            if Tables.LandmarkBuilding then
                local _lbc = 0
                for _lbid, _lb in pairs(Tables.LandmarkBuilding) do
                    if type(_lb) ~= 'table' then goto _lb_next end
                    if string.sub(tostring(_lbid), 1, #_actId_s) ~= _actId_s then goto _lb_next end
                    _lbc = _lbc + 1
                    if _lb.bundleName and _lb.bundleName ~= '' then
                        _checkPrefab('LandmarkBuilding', _lbid, _lb.bundleName, _lb.assetName)
                    end
                    ::_lb_next::
                end
                _tl('  [OK] LandmarkBuilding (actId='.._actId_s..'): '.._lbc..' rows checked')
            end
        end
    end
end

for _, _id in ipairs(_ids) do
    local _clientData = Tables.ActivityClientData and Tables.ActivityClientData[_id]
    if not _clientData then
        _e('ActivityClientData', _id, 'id', 'ERR_ID_NOT_FOUND')
    else
        _tl('[ID='..tostring(_id)..'] type='..tostring(_clientData.type)..' activityID='..tostring(_clientData.activityID or _id))
        _checkClientData(_id, _clientData)
    end

    -- ② 层级组链（可选，存在则额外验证）
    local _groupData = Tables.ActivityClientHierarchyGroupData
                       and Tables.ActivityClientHierarchyGroupData[_id]
    if _groupData then
        if type(_groupData.hierarchyActivityIDs) ~= 'table' then
            _e('ActivityClientHierarchyGroupData', _id, 'hierarchyActivityIDs', 'ERR_REQUIRED')
        else
            for _, _hid in ipairs(_groupData.hierarchyActivityIDs) do
                local _hData = Tables.ActivityClientHierarchyData
                               and Tables.ActivityClientHierarchyData[_hid]
                if not _hData then
                    _e('ActivityClientHierarchyGroupData', _id, 'hierarchyActivityIDs',
                        'ERR_REF:Tables.ActivityClientHierarchyData:'..tostring(_hid))
                else
                    local _actId = _hData.activityIds
                    if not _actId then
                        _e('ActivityClientHierarchyData', _hid, 'activityIds', 'ERR_REQUIRED')
                    else
                        local _act = Tables.ActivityClientData and Tables.ActivityClientData[_actId]
                        if not _act then
                            _e('ActivityClientHierarchyData', _hid, 'activityIds',
                                'ERR_REF:Tables.ActivityClientData:'..tostring(_actId))
                        else
                            _checkClientData(_actId, _act)
                        end
                    end
                    if _hData.openConditions ~= nil and type(_hData.openConditions) ~= 'table' then
                        _e('ActivityClientHierarchyData', _hid, 'openConditions',
                           'ERR_TYPE:table:'..type(_hData.openConditions))
                    end
                    if _hData.closeConditions ~= nil and type(_hData.closeConditions) ~= 'table' then
                        _e('ActivityClientHierarchyData', _hid, 'closeConditions',
                           'ERR_TYPE:table:'..type(_hData.closeConditions))
                    end
                end
            end
        end
    end
end


