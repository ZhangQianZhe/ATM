function export_tmp_types_final(selectedBlock, outFile)

%% ========= 参数 =========
if nargin < 1 || isempty(selectedBlock)
    selectedBlock = gcb;
end

if nargin < 2 || isempty(outFile)
    outFile = fullfile(pwd, 'Tmp_Types_FINAL.xlsx');
end

model = bdroot(selectedBlock);

fprintf('=== 开始分析（最终版）===\n');
fprintf('范围: %s\n', selectedBlock);

%% ========= 更新模型 =========
load_system(model);
set_param(model,'SimulationCommand','update');

%% ========= 查找 From / Goto =========
blocks = find_system(selectedBlock,...
    'LookUnderMasks','all',...
    'FollowLinks','on',...
    'Type','Block');

result = {};
row = 1;

for i = 1:numel(blocks)

    blk = blocks{i};

    %% BlockType
    try
        blkType = get_param(blk,'BlockType');
    catch
        continue;
    end

    if ~ismember(blkType,{'From','Goto'})
        continue;
    end

    %% Tag
    try
        tag = get_param(blk,'GotoTag');
    catch
        continue;
    end

    if isempty(tag) || ~endsWith(tag,'Tmp')
        continue;
    end

    %% ========= 找信号源 =========
    [srcBlk, srcType] = findSource(blk);

    %% ========= 获取类型 =========
    dtype = 'N/A';

    if strcmp(srcType,'Constant')
        % ⭐ Constant → 直接读参数
        try
            dtype = get_param(srcBlk,'OutDataTypeStr');
        catch
            dtype = 'ConstError';
        end

    elseif strcmp(srcType,'Inport')
        % ⭐ Inport → 从SLDD / Workspace
        try
            name = get_param(srcBlk,'Name');
            sig = evalin('base', name);

            if isa(sig,'Simulink.Signal')
                dtype = sig.DataType;
            else
                dtype = class(sig);
            end
        catch
            dtype = 'External-N/A';
        end
    end

    %% 保存
    [~, name] = fileparts(blk);

    result(row,:) = {blk, name, blkType, tag, dtype, srcType};
    row = row + 1;
end

%% ========= 输出 =========
if isempty(result)
    warning('没有找到符合条件的信号');
    return;
end

T = cell2table(result,...
    'VariableNames',{'BlockPath','BlockName','BlockType','Tag','DataType','SourceType'});

%% 去重
[~,idx] = unique(T(:,{'Tag','DataType'}),'rows');
T = T(idx,:);

%% 导出Excel
writetable(T,outFile);

fprintf('=== 完成 ===\n');
fprintf('输出文件: %s\n', outFile);

end


%% =========================================================
%% ⭐ 查找信号源（只找 Constant / Inport）
%% =========================================================
function [blk, type] = findSource(blk)

maxDepth = 100;
depth = 0;

while depth < maxDepth
    depth = depth + 1;

    type = get_param(blk,'BlockType');

    %% From → Goto
    if strcmp(type,'From')
        tag = get_param(blk,'GotoTag');

        gotoBlks = find_system(bdroot(blk),...
            'BlockType','Goto',...
            'GotoTag',tag);

        if isempty(gotoBlks)
            type = 'Unknown';
            return;
        end

        blk = gotoBlks{1};
        continue;
    end

    %% Goto → 输入源
    if strcmp(type,'Goto')
        ph = get_param(blk,'PortHandles');

        if isempty(ph.Inport)
            type = 'Unknown';
            return;
        end

        line = get_param(ph.Inport(1),'Line');

        if line == -1
            type = 'Unknown';
            return;
        end

        srcPort = get_param(line,'SrcPortHandle');
        blk = get_param(srcPort,'Parent');
        continue;
    end

    %% ⭐ 命中目标源
    if strcmp(type,'Constant') || strcmp(type,'Inport')
        return;
    end

    %% 继续往上找
    ph = get_param(blk,'PortHandles');

    if ~isempty(ph.Inport)
        line = get_param(ph.Inport(1),'Line');

        if line == -1
            type = 'Unknown';
            return;
        end

        srcPort = get_param(line,'SrcPortHandle');
        blk = get_param(srcPort,'Parent');
    else
        type = 'Unknown';
        return;
    end
end

type = 'Unknown';
end