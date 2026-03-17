% 请先在 Simulink 主模型画布上，单击选中 Stateflow Chart 对应的模块块
blk = gcbh;

if blk == -1
    error('当前没有选中任何模块，请先在Simulink画布上选中一个Stateflow Chart模块。');
end

blkPath = getfullname(blk);

rt = sfroot;
chartObj = rt.find('-isa', 'Stateflow.Chart', 'Path', blkPath);

if isempty(chartObj)
    error('当前选中的模块不是Stateflow Chart，或者没有找到对应Chart。');
end

if numel(chartObj) > 1
    warning('找到多个Chart，默认使用第一个。');
end

chartObj = chartObj(1);

% 找到该 Chart 下所有 Data
allData = chartObj.find('-isa', 'Stateflow.Data');

n = numel(allData);

Name         = cell(n,1);
Scope        = cell(n,1);
DataType     = cell(n,1);
InitialValue = cell(n,1);
Size         = cell(n,1);
Port         = cell(n,1);
Min          = cell(n,1);
Max          = cell(n,1);
Unit         = cell(n,1);
Path         = cell(n,1);

for i = 1:n
    d = allData(i);

    % ===== 基本信息 =====
    Name{i}  = safeGet(d, 'Name');
    Scope{i} = safeGet(d, 'Scope');
    Path{i}  = chartObj.Path;

    % ===== Data Type =====
    dt = '';
    dt = tryGet(@() d.DataType, dt);
    dt = tryGet(@() d.Props.Type.Method, dt);
    dt = tryGet(@() d.Props.Type.Name, dt);
    DataType{i} = toCharValue(dt);

    % ===== Initial Value =====
    iv = '';
    iv = tryGet(@() d.Props.InitialValue, iv);
    iv = tryGet(@() d.InitialValue, iv);
    InitialValue{i} = toCharValue(iv);

    % ===== Size =====
    sz = '';
    sz = tryGet(@() mat2str(d.Props.Array.Size), sz);
    sz = tryGet(@() mat2str(d.Size), sz);
    Size{i} = toCharValue(sz);

    % ===== Port =====
    pt = '';
    pt = tryGet(@() d.Port, pt);
    Port{i} = toCharValue(pt);

    % ===== Min / Max =====
    mn = '';
    mn = tryGet(@() d.Props.Range.Minimum, mn);
    mn = tryGet(@() d.Range.Minimum, mn);
    Min{i} = toCharValue(mn);

    mx = '';
    mx = tryGet(@() d.Props.Range.Maximum, mx);
    mx = tryGet(@() d.Range.Maximum, mx);
    Max{i} = toCharValue(mx);

    % ===== Unit =====
    un = '';
    un = tryGet(@() d.Props.Unit.Name, un);
    un = tryGet(@() d.Unit, un);
    Unit{i} = toCharValue(un);
end

T = table(Name, Scope, DataType, InitialValue, Size, Port, Min, Max, Unit, Path);

outFile = [chartObj.Name '_Symbols.xlsx'];
writetable(T, outFile);

disp(['导出完成: ', outFile]);


%% ===== 本地函数 =====
function val = tryGet(fcn, oldVal)
    % 如果 oldVal 已有值，就不覆盖
    if ~isempty(oldVal)
        val = oldVal;
        return;
    end
    try
        val = fcn();
    catch
        val = oldVal;
    end
end

function val = safeGet(obj, propName)
    try
        val = obj.(propName);
    catch
        val = '';
    end
    val = toCharValue(val);
end

function out = toCharValue(v)
    if isempty(v)
        out = '';
    elseif ischar(v)
        out = v;
    elseif isstring(v)
        out = char(v);
    elseif isnumeric(v) || islogical(v)
        if isscalar(v)
            out = num2str(v);
        else
            out = mat2str(v);
        end
    else
        try
            out = char(v);
        catch
            try
                out = evalc('disp(v)');
                out = strtrim(out);
            catch
                out = '';
            end
        end
    end
end