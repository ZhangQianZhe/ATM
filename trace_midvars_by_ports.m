function results = trace_midvars_by_ports(targetSubsystem, excelFile)
% trace_midvars_by_ports
%
% 功能：
% 1) 指定一个子模块，按其一级 Inport / Outport 建立候选项
% 2) 沿端口对应连线 / Goto-From 链向源头追踪
% 3) 若最终源头来自顶层 Inport，则判为模型输入并排除
% 4) 若候选属于顶层 Outport / 模型输出链，则判为模型输出并排除
% 5) 若源头来自内部子模块 Outport 或内部计算输出，则判为中间变量并保留
% 6) Name 统一使用输入/输出端口名
% 7) 若 Tag 与端口名不一致，则 IsTagMismatch=true
% 8) 可选导出 Excel，并将 Tag 不一致项整行标红
%
% 用法：
%   results = trace_midvars_by_ports(gcb);
%   results = trace_midvars_by_ports(gcb, fullfile(pwd, 'midvars_result.xlsx'));
%   results = trace_midvars_by_ports('YourModel/YourSubsystem', fullfile(pwd, 'midvars_result.xlsx'));
%
% 输出列：
%   CandidateType   候选类型：Inport / Outport
%   Name            端口名（统一名称）
%   Tag             最近追踪到的 Tag（如有）
%   IsTagMismatch   Tag 与端口名是否不一致
%   Keep            是否保留为中间变量
%   Class           model_input / model_output / internal_outport / internal_calc / unresolved
%   OutputReason    top_out_name / output_path / model_input / internal / unresolved
%   PortBlock       候选端口块路径
%   SourceBlock     最终源头块路径（向上游追踪结果）

    if nargin < 1 || isempty(targetSubsystem)
        targetSubsystem = gcb;
    end
    if nargin < 2
        excelFile = '';
    end

    if ~bdIsLoaded(bdroot(targetSubsystem))
        error('模型未加载：%s', bdroot(targetSubsystem));
    end

    if ~strcmp(get_param(targetSubsystem, 'Type'), 'block')
        error('targetSubsystem 必须是一个 block 路径。');
    end

    model = bdroot(targetSubsystem);

    % 顶层输出名：新增兜底排除
    topOutNames = getTopLevelOutportNames(model);

    % 收集一级 Inport / Outport
    inports  = find_system(targetSubsystem, 'SearchDepth', 1, 'BlockType', 'Inport');
    outports = find_system(targetSubsystem, 'SearchDepth', 1, 'BlockType', 'Outport');

    candidates = {};
    for i = 1:numel(inports)
        candidates(end+1, :) = {inports{i}, 'Inport'}; %#ok<AGROW>
    end
    for i = 1:numel(outports)
        candidates(end+1, :) = {outports{i}, 'Outport'}; %#ok<AGROW>
    end

    if isempty(candidates)
        warning('子模块 %s 下未找到一级 Inport/Outport。', targetSubsystem);
        results = table();
        return;
    end

    rows = {};
    for i = 1:size(candidates, 1)
        portBlk  = candidates{i, 1};
        candType = candidates{i, 2};

        portName = strtrim(safeGetParam(portBlk, 'Name', ''));
        if isempty(portName)
            portName = getSimpleName(portBlk);
        end

        % 起点
        switch candType
            case 'Inport'
                startInfo = getSourceFromSubsystemInport(portBlk, targetSubsystem);
            case 'Outport'
                startInfo = getSourceFromOutportInput(portBlk);
            otherwise
                startInfo = emptyTraceInfo();
        end

        % 向上游追源头
        trace = traceToUltimateSource(startInfo, model);

        % 向下游判断是否属于模型输出链
        isModelOutput = isSignalOnModelOutputPath(portBlk, candType, targetSubsystem, model);

        % 新增：按“名称是否为顶层 Outport”兜底排除
        isTopOutName = ismember(strtrim(portName), topOutNames);

        % 最终分类
        if strcmp(trace.Class, 'model_input')
            keep = false;
            finalClass = 'model_input';
            outputReason = 'model_input';

        elseif isTopOutName
            keep = false;
            finalClass = 'model_output';
            outputReason = 'top_out_name';

        elseif isModelOutput
            keep = false;
            finalClass = 'model_output';
            outputReason = 'output_path';

        else
            keep = ismember(trace.Class, {'internal_outport', 'internal_calc'});
            finalClass = trace.Class;

            if keep
                outputReason = 'internal';
            else
                outputReason = 'unresolved';
            end
        end

        % Tag 与端口名是否不一致
        isMismatch = false;
        if ~isempty(trace.Tag)
            isMismatch = ~strcmp(trace.Tag, portName);
        end

        rows(end+1, :) = { ...
            candType, ...
            portName, ...
            trace.Tag, ...
            isMismatch, ...
            keep, ...
            finalClass, ...
            outputReason, ...
            portBlk, ...
            trace.SourceBlock ...
        }; %#ok<AGROW>
    end

    results = cell2table(rows, 'VariableNames', { ...
        'CandidateType', ...
        'Name', ...
        'Tag', ...
        'IsTagMismatch', ...
        'Keep', ...
        'Class', ...
        'OutputReason', ...
        'PortBlock', ...
        'SourceBlock' ...
    });

    results = sortrows(results, {'Keep','CandidateType','Name'}, {'descend','ascend','ascend'});

    disp('=== 全部候选追踪结果 ===');
    disp(results);

    disp('=== 保留的中间变量 ===');
    disp(results(results.Keep, :));

    if ~isempty(excelFile)
        export_midvars_to_excel(results, excelFile);
        fprintf('Excel 已导出：%s\n', excelFile);
    end
end

%% =========================================================================
function info = getSourceFromSubsystemInport(inportBlk, targetSubsystem)
    info = emptyTraceInfo();

    try
        portNum = str2double(get_param(inportBlk, 'Port'));
        parentPH = get_param(targetSubsystem, 'PortHandles');

        if portNum > numel(parentPH.Inport)
            return;
        end

        parentInH = parentPH.Inport(portNum);
        lineH = get_param(parentInH, 'Line');
        if lineH == -1
            return;
        end

        srcPortH = get_param(lineH, 'SrcPortHandle');
        if srcPortH == -1
            return;
        end

        srcBlk = get_param(srcPortH, 'Parent');
        info.Block = srcBlk;
        info.PortHandle = srcPortH;

        if strcmp(safeGetParam(srcBlk, 'BlockType', ''), 'Goto')
            info.Tag = safeGetParam(srcBlk, 'GotoTag', '');
        end
    catch
    end
end

%% =========================================================================
function info = getSourceFromOutportInput(outportBlk)
    info = emptyTraceInfo();

    try
        ph = get_param(outportBlk, 'PortHandles');
        if ~isfield(ph, 'Inport') || isempty(ph.Inport) || ph.Inport(1) == -1
            return;
        end

        inH = ph.Inport(1);
        lineH = get_param(inH, 'Line');
        if lineH == -1
            return;
        end

        srcPortH = get_param(lineH, 'SrcPortHandle');
        if srcPortH == -1
            return;
        end

        srcBlk = get_param(srcPortH, 'Parent');
        info.Block = srcBlk;
        info.PortHandle = srcPortH;

        if strcmp(safeGetParam(srcBlk, 'BlockType', ''), 'Goto')
            info.Tag = safeGetParam(srcBlk, 'GotoTag', '');
        end
    catch
    end
end

%% =========================================================================
function trace = traceToUltimateSource(startInfo, model)
    trace = emptyTraceInfo();
    trace.Class = 'unresolved';

    if isempty(startInfo.Block)
        return;
    end

    cur = startInfo;
    visited = containers.Map('KeyType','char','ValueType','double');

    maxHop = 300;
    for hop = 1:maxHop
        key = makeVisitKey(cur);
        if isKey(visited, key)
            trace.SourceBlock = cur.Block;
            return;
        end
        visited(key) = 1;

        blk = cur.Block;
        if isempty(blk) || ~ishandleSafe(blk)
            trace.SourceBlock = '';
            trace.Class = 'unresolved';
            return;
        end

        blkType = safeGetParam(blk, 'BlockType', '');

        if isempty(trace.Tag) && ~isempty(cur.Tag)
            trace.Tag = cur.Tag;
        end

        switch blkType
            case 'From'
                tag = safeGetParam(blk, 'GotoTag', '');
                if isempty(trace.Tag)
                    trace.Tag = tag;
                end

                gotoBlk = findMatchingGoto(blk, tag, model);
                if isempty(gotoBlk)
                    trace.SourceBlock = blk;
                    trace.Class = 'unresolved';
                    return;
                end

                next = getSourceFromGotoInput(gotoBlk);
                if isempty(next.Block)
                    trace.SourceBlock = gotoBlk;
                    trace.Class = 'unresolved';
                    return;
                end
                if isempty(next.Tag)
                    next.Tag = tag;
                end
                cur = next;

            case 'Goto'
                if isempty(trace.Tag)
                    trace.Tag = safeGetParam(blk, 'GotoTag', '');
                end
                next = getSourceFromGotoInput(blk);
                if isempty(next.Block)
                    trace.SourceBlock = blk;
                    trace.Class = 'unresolved';
                    return;
                end
                cur = next;

            case 'Inport'
                parent = safeGetParam(blk, 'Parent', '');
                if strcmp(parent, model)
                    trace.SourceBlock = blk;
                    trace.Class = 'model_input';
                    return;
                else
                    next = getSourceFromSubsystemInport(blk, parent);
                    if isempty(next.Block)
                        trace.SourceBlock = blk;
                        trace.Class = 'unresolved';
                        return;
                    end
                    cur = next;
                end

            case 'Outport'
                parent = safeGetParam(blk, 'Parent', '');
                if ~strcmp(parent, model)
                    trace.SourceBlock = blk;
                    trace.Class = 'internal_outport';
                    return;
                else
                    trace.SourceBlock = blk;
                    trace.Class = 'model_output';
                    return;
                end

            otherwise
                trace.SourceBlock = blk;
                trace.Class = 'internal_calc';
                return;
        end
    end

    trace.SourceBlock = cur.Block;
    if isempty(trace.Class)
        trace.Class = 'unresolved';
    end
end

%% =========================================================================
function info = getSourceFromGotoInput(gotoBlk)
    info = emptyTraceInfo();

    try
        ph = get_param(gotoBlk, 'PortHandles');
        if ~isfield(ph, 'Inport') || isempty(ph.Inport) || ph.Inport(1) == -1
            return;
        end

        inH = ph.Inport(1);
        lineH = get_param(inH, 'Line');
        if lineH == -1
            return;
        end

        srcPortH = get_param(lineH, 'SrcPortHandle');
        if srcPortH == -1
            return;
        end

        srcBlk = get_param(srcPortH, 'Parent');
        info.Block = srcBlk;
        info.PortHandle = srcPortH;
        info.Tag = safeGetParam(gotoBlk, 'GotoTag', '');
    catch
    end
end

%% =========================================================================
function gotoBlk = findMatchingGoto(fromBlk, tag, model)
    gotoBlk = '';

    gotos = find_system(model, ...
        'LookUnderMasks', 'all', ...
        'FollowLinks', 'on', ...
        'BlockType', 'Goto', ...
        'GotoTag', tag);

    if isempty(gotos)
        return;
    end

    bestScore = -inf;
    bestBlk = '';
    fromParent = safeGetParam(fromBlk, 'Parent', '');

    for i = 1:numel(gotos)
        g = gotos{i};
        gp = safeGetParam(g, 'Parent', '');
        score = commonPathScore(fromParent, gp);
        if score > bestScore
            bestScore = score;
            bestBlk = g;
        end
    end

    gotoBlk = bestBlk;
end

%% =========================================================================
function tf = isSignalOnModelOutputPath(portBlk, candType, targetSubsystem, model)
    tf = false;

    try
        switch candType
            case 'Outport'
                tf = doesSubsystemOutportLeadToTopOutport(portBlk, targetSubsystem, model);
                if tf
                    return;
                end

                srcInfo = getSourceFromOutportInput(portBlk);
                if isempty(srcInfo.Block)
                    return;
                end
                tf = traceForwardToTopOutport(srcInfo.Block, model);

            case 'Inport'
                tf = doesSubsystemInportLeadToTopOutport(portBlk, targetSubsystem, model);

            otherwise
                tf = false;
        end
    catch
        tf = false;
    end
end

%% =========================================================================
function tf = doesSubsystemOutportLeadToTopOutport(innerOutportBlk, targetSubsystem, model)
    tf = false;

    try
        portNum = str2double(get_param(innerOutportBlk, 'Port'));
        parentPH = get_param(targetSubsystem, 'PortHandles');

        if portNum > numel(parentPH.Outport)
            return;
        end

        parentOutH = parentPH.Outport(portNum);
        lineH = get_param(parentOutH, 'Line');
        if lineH == -1
            return;
        end

        dstPorts = get_param(lineH, 'DstPortHandle');
        dstPorts = normalizePortHandles(dstPorts);

        for i = 1:numel(dstPorts)
            dstPortH = dstPorts(i);
            if dstPortH == -1
                continue;
            end

            dstBlk = get_param(dstPortH, 'Parent');
            if isTopLevelOutportBlock(dstBlk, model)
                tf = true;
                return;
            end

            if traceForwardToTopOutport(dstBlk, model)
                tf = true;
                return;
            end
        end
    catch
        tf = false;
    end
end

%% =========================================================================
function tf = doesSubsystemInportLeadToTopOutport(innerInportBlk, ~, model)
    tf = false;

    try
        ph = get_param(innerInportBlk, 'PortHandles');
        if ~isfield(ph, 'Outport') || isempty(ph.Outport) || ph.Outport(1) == -1
            return;
        end

        outH = ph.Outport(1);
        lineH = get_param(outH, 'Line');
        if lineH == -1
            return;
        end

        dstPorts = get_param(lineH, 'DstPortHandle');
        dstPorts = normalizePortHandles(dstPorts);

        for i = 1:numel(dstPorts)
            dstPortH = dstPorts(i);
            if dstPortH == -1
                continue;
            end

            dstBlk = get_param(dstPortH, 'Parent');
            if traceForwardToTopOutport(dstBlk, model)
                tf = true;
                return;
            end
        end
    catch
        tf = false;
    end
end

%% =========================================================================
function tf = traceForwardToTopOutport(startBlk, model)
    tf = false;

    visited = containers.Map('KeyType','char','ValueType','double');
    queue = {startBlk};
    hop = 0;
    maxHop = 2000;

    while ~isempty(queue) && hop < maxHop
        hop = hop + 1;

        curBlk = queue{1};
        queue(1) = [];

        if isempty(curBlk) || ~ishandleSafe(curBlk)
            continue;
        end

        if isKey(visited, curBlk)
            continue;
        end
        visited(curBlk) = 1;

        if isTopLevelOutportBlock(curBlk, model)
            tf = true;
            return;
        end

        blkType = safeGetParam(curBlk, 'BlockType', '');

        % 若是内部 Outport，则映射到父层继续往下走
        if strcmp(blkType, 'Outport')
            parent = safeGetParam(curBlk, 'Parent', '');
            if ~strcmp(parent, model)
                if traceFromInnerOutportToParentDownstream(curBlk, parent, model, queue, visited)
                    tf = true;
                    return;
                end
                continue;
            end
        end

        ph = [];
        try
            ph = get_param(curBlk, 'PortHandles');
        catch
        end
        if isempty(ph) || ~isfield(ph, 'Outport') || isempty(ph.Outport)
            continue;
        end

        outports = ph.Outport;
        for k = 1:numel(outports)
            outH = outports(k);
            if outH == -1
                continue;
            end

            lineH = safeGetParam(outH, 'Line', -1);
            if isequal(lineH, -1)
                continue;
            end

            dstPorts = safeGetParam(lineH, 'DstPortHandle', []);
            dstPorts = normalizePortHandles(dstPorts);

            for m = 1:numel(dstPorts)
                dstPortH = dstPorts(m);
                if dstPortH == -1
                    continue;
                end

                dstBlk = safeGetParam(dstPortH, 'Parent', '');
                if isempty(dstBlk)
                    continue;
                end

                if isTopLevelOutportBlock(dstBlk, model)
                    tf = true;
                    return;
                end

                if ~isKey(visited, dstBlk)
                    queue{end+1} = dstBlk; %#ok<AGROW>
                end
            end
        end
    end
end

%% =========================================================================
function tf = traceFromInnerOutportToParentDownstream(innerOutportBlk, parentSubsystem, model, queue, visited)
    tf = false;

    try
        portNum = str2double(get_param(innerOutportBlk, 'Port'));
        parentPH = get_param(parentSubsystem, 'PortHandles');

        if portNum > numel(parentPH.Outport)
            return;
        end

        parentOutH = parentPH.Outport(portNum);
        lineH = get_param(parentOutH, 'Line');
        if lineH == -1
            return;
        end

        dstPorts = get_param(lineH, 'DstPortHandle');
        dstPorts = normalizePortHandles(dstPorts);

        for i = 1:numel(dstPorts)
            dstPortH = dstPorts(i);
            if dstPortH == -1
                continue;
            end

            dstBlk = get_param(dstPortH, 'Parent');
            if isempty(dstBlk)
                continue;
            end

            if isTopLevelOutportBlock(dstBlk, model)
                tf = true;
                return;
            end

            if ~isKey(visited, dstBlk)
                queue{end+1} = dstBlk; %#ok<AGROW>
            end
        end
    catch
        tf = false;
    end
end

%% =========================================================================
function tf = isTopLevelOutportBlock(blk, model)
    tf = false;
    try
        tf = strcmp(get_param(blk, 'BlockType'), 'Outport') && strcmp(get_param(blk, 'Parent'), model);
    catch
        tf = false;
    end
end

%% =========================================================================
function names = getTopLevelOutportNames(model)
% 获取顶层 Outport 名称列表
    names = {};
    try
        outs = find_system(model, 'SearchDepth', 1, 'BlockType', 'Outport');
        names = cell(size(outs));
        for i = 1:numel(outs)
            names{i} = strtrim(get_param(outs{i}, 'Name'));
        end
        names = names(~cellfun(@isempty, names));
        names = unique(names);
    catch
        names = {};
    end
end

%% =========================================================================
function arr = normalizePortHandles(x)
    if isempty(x)
        arr = [];
        return;
    end

    if iscell(x)
        arr = [];
        for i = 1:numel(x)
            arr = [arr, x{i}]; %#ok<AGROW>
        end
    else
        arr = x;
    end

    arr = arr(:).';
end

%% =========================================================================
function score = commonPathScore(p1, p2)
    s1 = strsplit(p1, '/');
    s2 = strsplit(p2, '/');
    n = min(numel(s1), numel(s2));
    score = 0;
    for i = 1:n
        if strcmp(s1{i}, s2{i})
            score = score + 1;
        else
            break;
        end
    end
end

%% =========================================================================
function key = makeVisitKey(info)
    blk = '';
    if isfield(info, 'Block') && ~isempty(info.Block)
        blk = info.Block;
    end

    ph = -1;
    if isfield(info, 'PortHandle') && ~isempty(info.PortHandle)
        ph = info.PortHandle;
    end

    tg = '';
    if isfield(info, 'Tag') && ~isempty(info.Tag)
        tg = info.Tag;
    end

    key = sprintf('%s|%d|%s', blk, ph, tg);
end

%% =========================================================================
function s = emptyTraceInfo()
    s = struct( ...
        'Block', '', ...
        'PortHandle', [], ...
        'Tag', '', ...
        'SourceBlock', '', ...
        'Class', '' ...
    );
end

%% =========================================================================
function v = safeGetParam(obj, name, defaultVal)
    try
        v = get_param(obj, name);
    catch
        v = defaultVal;
    end
end

%% =========================================================================
function name = getSimpleName(pathStr)
    parts = strsplit(pathStr, '/');
    name = parts{end};
end

%% =========================================================================
function tf = ishandleSafe(blk)
    tf = false;
    try
        get_param(blk, 'Handle');
        tf = true;
    catch
        tf = false;
    end
end

%% =========================================================================
function export_midvars_to_excel(results, excelFile)
    if nargin < 2 || isempty(excelFile)
        error('请提供 excelFile 路径。');
    end

    if ~istable(results)
        error('results 必须是 table。');
    end

    [folderPath, baseName, ext] = fileparts(excelFile);
    if isempty(ext)
        ext = '.xlsx';
    end
    if isempty(folderPath)
        folderPath = pwd;
    end
    if ~exist(folderPath, 'dir')
        mkdir(folderPath);
    end

    excelFile = fullfile(folderPath, [baseName, ext]);

    allTbl  = results;
    keptTbl = results(results.Keep, :);

    if exist(excelFile, 'file')
        delete(excelFile);
    end

    writetable(allTbl,  excelFile, 'Sheet', 'AllResults');
    writetable(keptTbl, excelFile, 'Sheet', 'KeptMidVars');

    try
        markMismatchRowsRed(excelFile, 'AllResults', allTbl);
        markMismatchRowsRed(excelFile, 'KeptMidVars', keptTbl);
    catch ME
        warning('Excel 标红失败，但文件已导出成功。原因：%s', ME.message);
    end
end

%% =========================================================================
function markMismatchRowsRed(excelFile, sheetName, tbl)
    if isempty(tbl)
        return;
    end

    excelFile = char(java.io.File(excelFile).getCanonicalPath());
    if ~exist(excelFile, 'file')
        error('Excel 文件不存在：%s', excelFile);
    end

    if ~any(strcmp(tbl.Properties.VariableNames, 'IsTagMismatch'))
        return;
    end

    excel = actxserver('Excel.Application');
    excel.Visible = false;
    excel.DisplayAlerts = false;

    wb = excel.Workbooks.Open(excelFile);
    ws = wb.Worksheets.Item(sheetName);

    nRows = height(tbl);
    nCols = width(tbl);

    % 红色字体
    redColor = 255;

    for i = 1:nRows
        if logical(tbl.IsTagMismatch(i))
            excelRow = i + 1; % 第1行表头
            rowRange = ws.Range(ws.Cells(excelRow, 1), ws.Cells(excelRow, nCols));
            rowRange.Font.Color = redColor;
            rowRange.Font.Bold = true;
        end
    end

    ws.Columns.AutoFit;
    wb.Save();
    wb.Close(false);
    excel.Quit();
    delete(excel);
end