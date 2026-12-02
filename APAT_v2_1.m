classdef APAT_v2_1 < matlab.apps.AppBase
    % APAT v2.1: APAT_v2 + Excel patterns (matrix workbooks, θ × φ matrix sheets, generic sheets), θ × φ matrix text files,
    % Format selector for 6-column generic tables, and fixes marked "v2.1:" (FFE label, AR cap, coverage detection, GRASP .cut fold, dead controls)

    % Properties that correspond to app components
    properties (Access = public) 
        UIFigure                       matlab.ui.Figure
        GridLayout                     matlab.ui.container.GridLayout
        TabGroup                       matlab.ui.container.TabGroup
        Tab1_Single                    matlab.ui.container.Tab
        Single_Grid                    matlab.ui.container.GridLayout
        Single_panelParam              matlab.ui.container.Panel
        Single_gridPanel_Param         matlab.ui.container.GridLayout
        Single_Button_Reset            matlab.ui.control.Button
        Single_DropDown_FFD            matlab.ui.control.DropDown
        FFDFreqDropDownLabel           matlab.ui.control.Label
        Single_DropDown_Format         matlab.ui.control.DropDown   % v2.1
        FormatDropDownLabel            matlab.ui.control.Label      % v2.1
        Single_Export_UAN              matlab.ui.control.Button
        Single_Export_Output           matlab.ui.control.Button
        Single_Button_Coverage         matlab.ui.control.Button
        Single_Button_Process          matlab.ui.control.Button
        Single_DropDown_step           matlab.ui.control.DropDown
        Single_DropDown_R              matlab.ui.control.DropDown
        Single_Spinner_R               matlab.ui.control.Spinner
        DistanceLabel                  matlab.ui.control.Label
        Single_Button_Load             matlab.ui.control.Button
        Single_DropDown_Pt             matlab.ui.control.DropDown
        Single_Spinner_Pt              matlab.ui.control.Spinner
        TransmitPowerLabel             matlab.ui.control.Label
        Single_Spinner_Loss            matlab.ui.control.Spinner
        LossindBLabel                  matlab.ui.control.Label
        Single_Spinner_Rw              matlab.ui.control.Spinner
        IncidentWaveARRwPLFLabel       matlab.ui.control.Label
        Single_DropDown_RxPol          matlab.ui.control.DropDown
        RxPolLabel                     matlab.ui.control.Label
        Single_EditField_Path          matlab.ui.control.EditField
        InputPatternLabel              matlab.ui.control.Label
        Single_StatusBar               matlab.ui.control.Label
        Single_Panel_plotControl       matlab.ui.container.Panel
        Single_gridPanel_Ctrl          matlab.ui.container.GridLayout
        Single_Switch_360_180          matlab.ui.control.Switch
        Single_gridSwitches            matlab.ui.container.GridLayout   % v2.1: the aligned switches
        Single_Label_3dSphTitle        matlab.ui.control.Label          % v2.1: 3D Spherical title
        Single_Label_3dPolTitle        matlab.ui.control.Label          % v2.1: 3D Polar title
        AdjustColorbarLabel            matlab.ui.control.Label
        Single_Button_Clim             matlab.ui.control.Button
        Singel_CheckBox_overlayCut     matlab.ui.control.CheckBox
        Single_CheckBox_grid           matlab.ui.control.CheckBox   % v2.1: Show Grid
        Single_Switch_EHplane          matlab.ui.control.Switch
        CutvalueSpinnerLabel           matlab.ui.control.Label
        Single_DropDown_cutField       matlab.ui.control.DropDown   % v2.1: Cut Fields, the polarized E-field pair of the cut
        Single_Plot_Cstep              matlab.ui.control.Spinner
        ColorbarstepLabel              matlab.ui.control.Label
        Single_Plot_Cmin               matlab.ui.control.Spinner
        ColorbarminLabel               matlab.ui.control.Label
        Single_Plot_Cmax               matlab.ui.control.Spinner
        ColorbarmaxLabel               matlab.ui.control.Label
        Single_DropDown_cutValue       matlab.ui.control.Spinner
        Single_DropDown_cutType        matlab.ui.control.DropDown
        CuttypeDropDownLabel           matlab.ui.control.Label
        Single_DropDown_Component      matlab.ui.control.DropDown
        ComponentLabel                 matlab.ui.control.Label
        Single_tabData                 matlab.ui.container.TabGroup
        Single_tabDataOut              matlab.ui.container.Tab
        Single_gridDataOut             matlab.ui.container.GridLayout
        Single_Table_DataOut           matlab.ui.control.Table
        Single_tabDataIn               matlab.ui.container.Tab
        Single_gridDataIn              matlab.ui.container.GridLayout
        Single_Table_DataIn            matlab.ui.control.Table
        MetadataTab                    matlab.ui.container.Tab
        Single_gridMetadata            matlab.ui.container.GridLayout
        Single_Table_metadata          matlab.ui.control.Table
        Single_DropDown_output         matlab.ui.control.DropDown
        Single_Panel_Rect              matlab.ui.container.Panel
        Single_gridPanel_Cut           matlab.ui.container.GridLayout
        Single_tabCut                  matlab.ui.container.TabGroup
        Single_tabPolarPlot            matlab.ui.container.Tab
        Single_Grid_Polar              matlab.ui.container.GridLayout
        Single_gridEcut                matlab.ui.container.GridLayout
        CheckBox_Et                    matlab.ui.control.CheckBox
        CheckBox_Er                    matlab.ui.control.CheckBox
        CheckBox_El                    matlab.ui.control.CheckBox
        Button_ExportCut               matlab.ui.control.Button
        Range_Cut_Max                  matlab.ui.control.Spinner
        Range_Cut_Min                  matlab.ui.control.Spinner
        Label_HPBW                     matlab.ui.control.Label
        Button_HPBW                    matlab.ui.control.StateButton
        Range_Cut                      matlab.ui.control.RangeSlider
        Single_tabRectPlot             matlab.ui.container.Tab
        Single_gridRect                matlab.ui.container.GridLayout
        Single_AxesRect                matlab.ui.control.UIAxes
        Single_Panel_fullPattern       matlab.ui.container.Panel
        Single_gridPanel_full          matlab.ui.container.GridLayout
        Single_tabPlots                matlab.ui.container.TabGroup
        Single_tabContour              matlab.ui.container.Tab
        Single_gridContour             matlab.ui.container.GridLayout
        Range_Ctr_Min                  matlab.ui.control.Spinner
        Range_Ctr_Max                  matlab.ui.control.Spinner
        Range_Ctr                      matlab.ui.control.RangeSlider
        Single_Axes_Ctr                matlab.ui.control.UIAxes
        Single_tabCircular             matlab.ui.container.Tab
        Single_gridCircular            matlab.ui.container.GridLayout
        Range_Cir_Min                  matlab.ui.control.Spinner
        Range_Cir_Max                  matlab.ui.control.Spinner
        Range_Cir                      matlab.ui.control.RangeSlider
        Single_tab3DSpherical          matlab.ui.container.Tab
        Single_grid3dSpherical         matlab.ui.container.GridLayout
        Range_3dSph_Min                matlab.ui.control.Spinner
        Range_3dSph_Max                matlab.ui.control.Spinner
        Range_3dSph                    matlab.ui.control.RangeSlider
        Single_Axes_3dSph              matlab.ui.control.UIAxes
        Single_tab3DPolar              matlab.ui.container.Tab
        Single_grid3dPolar             matlab.ui.container.GridLayout
        Range_3dPol_Min                matlab.ui.control.Spinner
        Range_3dPol_Max                matlab.ui.control.Spinner
        Range_3dPol                    matlab.ui.control.RangeSlider
        Single_Axes_3dPol              matlab.ui.control.UIAxes
        Single_tab3DRect               matlab.ui.container.Tab
        Single_grid3dRect              matlab.ui.container.GridLayout
        Range_3dRect_Min               matlab.ui.control.Spinner
        Range_3dRect_Max               matlab.ui.control.Spinner
        Range_3dRect                   matlab.ui.control.RangeSlider
        Single_Axes_3dRect             matlab.ui.control.UIAxes
        Tab2_Coverage                  matlab.ui.container.Tab
        Cov_Grid                       matlab.ui.container.GridLayout
        Cov_Panel_Results              matlab.ui.container.Panel
        GridLayout2                    matlab.ui.container.GridLayout
        Cov_Spinner_XMin               matlab.ui.control.Spinner
        Cov_Spinner_XMax               matlab.ui.control.Spinner
        Cov_Spinner_XRange             matlab.ui.control.RangeSlider
        Cov_Tabel                      matlab.ui.control.Table
        Cov_Tree                       matlab.ui.container.CheckBoxTree
        Cov_TreeNode_Results           matlab.ui.container.TreeNode
        Cov_Axes                       matlab.ui.control.UIAxes
        Cov_StatusBar                  matlab.ui.control.Label
        Cov_Panel_Param                matlab.ui.container.Panel
        Cov_gridPanel_Parm             matlab.ui.container.GridLayout
        Cov_DropDown_OrientationLabel  matlab.ui.control.Label
        Cov_Button_queryThresh         matlab.ui.control.Button
        Cov_Button_queryCov            matlab.ui.control.Button
        Cov_DropDown_Component         matlab.ui.control.DropDown
        Cov_DropDown_Format            matlab.ui.control.DropDown   % v2.1
        Cov_DropDown_FormatLabel       matlab.ui.control.Label      % v2.1
        Cov_DropDown_ComponentLabel    matlab.ui.control.Label
        Cov_Spinner_queryThresh        matlab.ui.control.Spinner
        ThreshLabel                    matlab.ui.control.Label
        Cov_Spinner_queryCov           matlab.ui.control.Spinner
        Cov_Spinner_XMinLabel          matlab.ui.control.Label
        Cov_Button_toMain              matlab.ui.control.Button
        Cov_Button_Clear               matlab.ui.control.Button
        Cov_Spinner_ConeAng            matlab.ui.control.Spinner
        ConeAngleLabel                 matlab.ui.control.Label
        Cov_Spinner_ConePH             matlab.ui.control.Spinner
        ConeLabel                      matlab.ui.control.Label
        Cov_Spinner_ConeTH             matlab.ui.control.Spinner
        ConeSpinnerLabel               matlab.ui.control.Label
        Cov_Spinner_Step               matlab.ui.control.Spinner
        StepdBSpinnerLabel             matlab.ui.control.Label
        Cov_Spinner_ThreshMax          matlab.ui.control.Spinner
        ThresholdMaxdBSpinnerLabel     matlab.ui.control.Label
        Cov_Spinner_ThreshMin          matlab.ui.control.Spinner
        ThresholdMindBSpinnerLabel     matlab.ui.control.Label
        Cov_Button_Export              matlab.ui.control.Button
        Cov_Button_Reset               matlab.ui.control.Button
        Cov_Button_computeCov          matlab.ui.control.Button
        Cov_Button_Load                matlab.ui.control.Button
        Cov_EditField_filePath         matlab.ui.control.EditField
        AntennaPatternEditFieldLabel   matlab.ui.control.Label
        Cov_DropDown_Orientation       matlab.ui.control.DropDown
        Cov_ButtonGroup_CovType        matlab.ui.container.ButtonGroup
        Cov_ButtonGroup_Btn_Conical    matlab.ui.control.RadioButton
        Cov_ButtonGroup_Btn_Spherical  matlab.ui.control.RadioButton
    end


    properties (Access = public)
        % file info
        fileName    char = ''            % name.ext of loaded file
        filePath    char = ''            % full path of loaded file
        folderPath  char = ''            % folder of loaded file
        baseName    char = ''            % name (no extension)

        % data pipeline
        rawTbl      table                % original data as found in the file (input format)
        stdTbl      table                % standardized/normalized standard E-field table / gain table
        patTbl      table                % processed results (full resolution)
        viewTbl     table                % patTbl, optionally re-sampled to 1 deg
        uanTbl      table                % UAN E-fields export table
        ffdBlocks   cell  = {}           % one std table per FFD frequency block
        freqs       double = NaN         % FFD block frequencies (Hz)
        srcUD       struct               % source metadata (set by readFile)

        % metadata
        step        double = 1           % native angular step (deg)
        POB         double = NaN         % peak-of-beam gain (dB)
        POBth       double = NaN         % POB theta (deg)
        POBph       double = NaN         % POB phi (deg)
        maxE        double = NaN         % max(E_TH_dB, E_PH_dB) -- needed by XGTD/UAN
        polLabel    char  = 'n/a'        % dominant polarization
        boresight   char  = '+Z'         % detected boresight principal axis

        % plot helpers
        Single_paxCut       matlab.graphics.axis.PolarAxes % polar cut axes
        Single_paxPattern   matlab.graphics.axis.PolarAxes % polar contour-plot axes
        RangeGroups cell = {}            % {slider,minSpin,maxSpin,redrawFcn} per plot
        ColumnAll   cell = {}            % all output column names
        ColumnNames cell = {}            % filterable output column names
        cutLim      double = [-55, 25];  % Range & Min/Max Spinners Limits
        ctrLim      double = [-55, 25];  % Range & Min/Max Spinners Limits
        ctrBounds   double = [-70, 40]   % hard RangeSlider bounds/travel window
        covXLim     double = [-40, 10];  % Coverage Range & Min/Max Spinners Limits
        %covThresh  double = [-40, 10];  % maybe we need add another variable to store Threhold lim globally!

        % Range cached-handle
        AllRangeSliders
        AllMinRangeSpinners
        AllMaxRangeSpinners
        AllRangePlotTargets cell = cell(0,2)   % {handle, propertyName}
        FullRangeGroups
        CutRangeGroups
        CutRangeSliders    
        CutMinRangeSpinners
        CutMaxRangeSpinners
        CutRangePlotTargets cell = cell(0,2)
        FullRangeSliders
        FullMinRangeSpinners
        FullMaxRangeSpinners
        FullRangePlotTargets cell = cell(0,2)

        % coverage state
        covResults      struct
        covRunID        double = 0       % incremental coverage job id
        covMarks                         % xline/yline query markers
        statusTimer                      % v2.1: ends a transient status message (setStatus / restoreStatus)
        cameraLink                       % v2.1: one camera for the 3D Spherical and 3D Polar plots (linkprop)
    end

    methods (Access = private)

        function out = readFile(app, fp, fmt)
            % Universal loader → standardized table {Theta,Phi,Re_Eth,Im_Eth,Re_Eph,Im_Eph} (or gain/coverage table) + raw data + info
            % v2.1: fmt = Format of a 6-column table ('gain', 'linear_magphase', … as Single_DropDown_Format.ItemsData);
            %       '' or omitted → the Format its column headers name, else 'gain'
            if nargin < 3, fmt = ''; end
            [~,~,ext] = fileparts(fp);
            ext = upper(erase(ext, '.'));
            out = struct('rawTbl', table(), 'blocks', {{}}, 'freqs', NaN, 'userData', struct('source', ext, 'isGainOnly', false, 'isCoverage', false, 'isDep', false, 'format', ''));

            % ---- Generic tables (text or Excel): θ × φ matrix, gain-only pattern, E-field table (Format) OR coverage results
            if ismember(ext, {'CSV','TXT','DAT','XLSX','XLSM','XLS'})
                isXls = startsWith(ext, 'XLS');
                if isXls    % v2.1: XGTD matrix workbook: Etheta/Ephi (or RHCP/LHCP) _Gain_dBi + _Phase_degrees sheets, θ in B3↓, φ in C2→
                    sh = sheetnames(fp);
                    fam = ["Etheta", "Ephi"]; if ~any(strcmpi(sh, 'Etheta_Gain_dBi')), fam = ["RHCP", "LHCP"]; end
                    nm = reshape(fam + ["_Gain_dBi"; "_Phase_degrees"], 1, []);    % [gain 1, phase 1, gain 2, phase 2]
                    if all(ismember(lower(nm), lower(sh)))
                        Z = cell(1, 4);
                        for k = 1:4
                            R = readmatrix(fp, Sheet=sh(strcmpi(sh, nm(k))), Range='B2');   % φ along row 1, θ down column 1
                            if k == 1, th = R(2:end, 1); ph = R(1, 2:end); i = isfinite(th); j = isfinite(ph); end
                            Z{k} = R([false; i], [false, j]);
                            assert(isequaln(R(2:end, 1), th) && isequaln(R(1, 2:end), ph) && all(isfinite(Z{k}), 'all'), 'readFile:Excel', 'Sheet "%s" does not share the θ/φ grid of "%s".', nm(k), nm(1));
                        end
                        [TH, PH] = ndgrid(th(i), ph(j));
                        E = 10 .^ ([Z{1}(:), Z{3}(:)] / 20) .* exp(1i * deg2rad([Z{2}(:), Z{4}(:)]));   % E = 10^(dB/20)·e^(j·phase)
                        if fam(1) == "RHCP", E = [E(:,1) + E(:,2), (E(:,1) - E(:,2)) / 1i] / sqrt(2); end  % RHCP/LHCP → Eθ/Eφ
                        out.rawTbl = array2table([TH(:), PH(:), Z{1}(:), Z{2}(:), Z{3}(:), Z{4}(:)], 'VariableNames', [{'Theta','Phi'}, cellstr(nm)]);
                        out.blocks = {table(TH(:), PH(:), real(E(:,1)), imag(E(:,1)), real(E(:,2)), imag(E(:,2)), 'VariableNames', {'Theta','Phi','Re_Eth','Im_Eth','Re_Eph','Im_Eph'})};
                        out.userData.source = 'Excel Matrix';
                        C = readcell(fp, Sheet=1, Range='A1:H70');      % summary sheet: the frequency right of its label
                        [r, c] = find(cellfun(@(x) (ischar(x) || isstring(x)) && startsWith(strtrim(x), 'Pattern Simulation Freq', IgnoreCase=true), C), 1);
                        if ~isempty(r), v = C(r, c + 1:end); v = v(~cellfun(@(x) all(ismissing(x)), v)); end
                        if ~isempty(r) && ~isempty(v), out.freqs = str2double(string(v{1})) * 1e6; end   % MHz → Hz
                        return;
                    end
                    X = readmatrix(fp, Sheet=1);
                else
                    X = readmatrix(fp, FileType='text');
                end
                % v2.1: θ × φ matrix (φ along the first row, θ down the first column, or transposed) → gain-only pattern
                T = app.matrixTable(X(any(isfinite(X), 2), any(isfinite(X), 1)), fp);   % without title rows and empty margins
                if ~isempty(T)
                    out.rawTbl = T; out.blocks = {T};
                    out.userData.source = 'Matrix table'; out.userData.isGainOnly = true;
                    return;
                end

                if isXls
                    T = readtable(fp); T = rmmissing(T(:, vartype('numeric')));
                else
                    opts = detectImportOptions(fp, FileType='text', Delimiter={' ','\t',',',';'}, ConsecutiveDelimitersRule='join', LeadingDelimitersRule='ignore');
                    opts = setvartype(opts, 'double');
                    opts = setvaropts(opts, 'TrimNonNumeric', true);
                    T = rmmissing(readtable(fp, opts)); % use 'opts' to preserve input columns name if any
                end
                assert(width(T) >= 2 && ~isempty(T), 'readFile:InvalidFormat', 'File needs at least 2 numeric columns');

                % Cov or Gain
                range1 = max(T{:,1})-min(T{:,1});
                range2 = max(T{:,2})-min(T{:,2});
                % coverage results file: Threshold (monotone, not an angle) + one column per curve, every value within [0,100]
                % v2.1: all values tested (v2 tested only the span of col 2, so a sorted gain cut read as coverage)
                isCov = any(strcmp(fmt, {'', 'gain'})) && all(T{:,2:end} >= 0 & T{:,2:end} <= 100, 'all') && issorted(T{:,1},'strictmonotonic') ...
                    && ~contains(T.Properties.VariableNames{1}, {'theta','phi','ang','az','el'}, IgnoreCase=true);
                if isCov % || width(T) < 3
                    if startsWith(T.Properties.VariableNames{1}, 'Var')
                        T.Properties.VariableNames = [{'Threshold_dB'}, cellstr(compose('Coverage_%d', 1:width(T) - 1))];
                    end
                    % out.rawTbl = T; out.userData.isCoverage = isCov; out.userData.isGainOnly = ~isCov;
                    out.rawTbl = T; out.userData.isCoverage = true; out.userData.isGainOnly = false;
                    return;
                end

                % gain-only pattern: identify Theta/Phi by angular span
                if range1 > range2, T.Properties.VariableNames(1:2)={'Phi','Theta'};
                else,               T.Properties.VariableNames(1:2)={'Theta','Phi'};
                end
                T = movevars(T, 'Theta', 'Before', 1);            % canonical column order

                % v2.1: 6 columns → Format: gain columns, or Eθ/Eφ or RCP/LCP fields as dB + phase or re + im
                if width(T) == 6
                    v = lower(string(T.Properties.VariableNames(3:6)));
                    if isempty(fmt)   % the Format the headers name (e.g. E_TH_dB … E_PH_deg, Re_RHCP …), else gain
                        polar = nnz(contains(v, ["db", "mag"])) == 2 && nnz(contains(v, ["phase", "deg", "dg"])) == 2;
                        fmt = 'gain';
                        if polar || (all(contains(v([1 3]), "re")) && all(contains(v([2 4]), "im")))
                            k = find(contains(v, ["rcp", "rhcp", "lcp", "lhcp"]), 1);
                            basis = "linear";
                            if ~isempty(k), basis = "rcp_lcp"; if contains(v(k), ["lcp", "lhcp"]), basis = "lcp_rcp"; end, end
                            kinds = ["_reim", "_magphase"];
                            fmt = char(basis + kinds(1 + polar));
                        end
                    end
                    out.userData.format = fmt;
                    if ~strcmp(fmt, 'gain')
                        v = T{:, 3:6};
                        if endsWith(fmt, 'magphase')   % dB + degrees, grouped [m1 m2 p1 p2] or interleaved [m1 p1 m2 p2] (phases: columns past ±100)
                            big = max(abs(v), [], 1) > 100; m = [1 2]; p = [3 4];
                            if big(2) && ~big(3), m = [1 3]; p = [2 4]; end
                            E = 10 .^ (v(:, m) / 20) .* exp(1i * deg2rad(v(:, p)));   % E = 10^(dB/20)·e^(j·phase)
                        else
                            E = complex(v(:, [1 3]), v(:, [2 4]));                   % [Re1 Im1 Re2 Im2]
                        end
                        if startsWith(fmt, 'lcp'), E = E(:, [2 1]); end                                         % LCP first → RCP first
                        if ~startsWith(fmt, 'linear'), E = [E(:,1) + E(:,2), (E(:,1) - E(:,2)) / 1i] / sqrt(2); end   % RHCP/LHCP → Eθ/Eφ
                        out.rawTbl = T;
                        out.blocks = {table(T.Theta, T.Phi, real(E(:,1)), imag(E(:,1)), real(E(:,2)), imag(E(:,2)), 'VariableNames', {'Theta','Phi','Re_Eth','Im_Eth','Re_Eph','Im_Eph'})};
                        return;
                    end
                end
                out.rawTbl = T; out.blocks = {T};
                out.userData.isCoverage = isCov; out.userData.isGainOnly = ~isCov;
                out.userData.isCoverage = false; out.userData.isGainOnly = true;
                return;
            end

            % ---- TICRA/GRASP cuts (block structured, parsed line-by-line)
            if strcmp(ext, 'CUT')   % GRASP *.cut: repeated blocks of [title; V_INI V_INC V_NUM C ICOMP ICUT NCOMP; data]
                % First two cols = V‑Nr, H‑Nr ⟶ skip, next two = re/im pairs
                % Standard GRASP .cut: theta  Re(Eco) Im(Eco) Re(Ecx) Im(Ecx) | The Phi value is in the header; each block = one phi.
                out.userData.source = 'TICRA/GRASP CUT';
                % blocks = regexp(fileread(fp), '[^\n]*\n\s*(?<params>(?:[+-]?[\d.eEdD+-]+\s+){6}[+-]?[\d.eEdD+-]+)[^\n]*\n(?<field>[\s\d.eEdD+-]+)', 'names');
                % assert(~isempty(blocks), 'readFile:CUT', 'Could not parse any cut blocks.');
                % P = cell2mat(cellfun(@(p) sscanf(p,'%f',7), {blocks.params}, 'UniformOutput', false)).'; % [nCut x 7] % [V_INI V_INC V_NUM C ICOMP ICUT NCOMP]
                % F = cellfun(@(f) reshape(sscanf(f,'%f'), 4, []).', {blocks.field}, 'UniformOutput', false);
                % V = arrayfun(@(v0,dv,n) v0 + (0:n-1).'*dv, P(:,1), P(:,2), P(:,3), 'UniformOutput', false);
                % C = arrayfun(@(c,n) repmat(c,n,1),         P(:,4),         P(:,3), 'UniformOutput', false);
                % TH = vertcat(V{:});  PH = vertcat(C{:});  M = vertcat(F{:});
                % if P(1,6) == 2, [TH, PH] = deal(PH, TH); end    % ICUT=2: phi swept, theta constant
                
                lines = readlines(fp); lines(strlength(strtrim(lines)) == 0) = [];
                TH = []; PH = []; M = []; icomp = 1; icut = 1; i = 1;
                while i < numel(lines)
                    p = sscanf(lines(i + 1), '%f');
                    assert(numel(p) >= 7, 'parseCutFile:bad', 'Could not parse cut parameter line.');
                    vNum = p(3); icut = p(6); perLine = 2 * p(7);
                    % v2.1: ICOMP 1 Eθ/Eφ, 2 RHCP/LHCP, 3 Ludwig-3 co/cx (v2 read 3 as Eθ/Eφ); one ICOMP for the whole file
                    assert(ismember(p(5), 1:3) && (i == 1 || p(5) == icomp), 'readFile:CUT', ...
                        'GRASP cut: ICOMP %g is not supported (1: Eθ/Eφ, 2: RHCP/LHCP, 3: Ludwig-3 co/cx; one ICOMP per file).', p(5));
                    icomp = p(5);
                    blk = reshape(sscanf(strjoin(lines(i + 2:i + 1 + vNum), ' '), '%f'), perLine, []).';
                    v = p(1) + (0:vNum - 1)' * p(2);          % swept angle V
                    TH = [TH; v];                            %#ok<AGROW>
                    PH = [PH; repmat(p(4), vNum, 1)];        %#ok<AGROW>  constant angle C
                    if icomp == 3   % v2.1: Ludwig-3 → Eθ, Eφ at the sample's φ: Eθ = Eco·cosφ + Ecx·sinφ, Eφ = −Eco·sinφ + Ecx·cosφ
                        ph = repmat(p(4), vNum, 1); if icut == 2, ph = v; end
                        E = complex(blk(:, [1 3]), blk(:, [2 4]));   % [Eco, Ecx]
                        E = [E(:,1) .* cosd(ph) + E(:,2) .* sind(ph), -E(:,1) .* sind(ph) + E(:,2) .* cosd(ph)];
                        blk(:, 1:4) = [real(E(:,1)), imag(E(:,1)), real(E(:,2)), imag(E(:,2))];
                    end
                    M  = [M; blk(:, 1:4)];                   %#ok<AGROW>
                    i = i + 2 + vNum;
                end
                if icut == 2, [TH, PH] = deal(PH, TH); end   % ICUT=2: phi swept, theta constant
                single = isscalar(unique(PH));               % v2.1: one cut, tested before the fold (which turns a θ ∈ [−180°, 180°] cut into 2 φ planes)
                neg = TH < 0;                                % fold negative theta onto opposite phi: (−θ, φ) ≡ (θ, φ + 180°)
                if single && any(~neg), TH = TH(~neg); PH = PH(~neg); M = M(~neg, :); neg = false(size(TH)); end   % v2.1: a single cut: its θ ≥ 0 half is revolved
                PH(neg) = PH(neg) + 180; TH(neg) = -TH(neg);
                M(neg, :) = -M(neg, :);                      % v2.1: θ̂ and φ̂ (so both components) change sign across the pole
                if single                                    % single cut → body of revolution
                    phRep = (0:10:350)'; n = numel(TH);
                    TH = repmat(TH, numel(phRep), 1);
                    PH = repelem(phRep, n);
                    M  = repmat(M, numel(phRep), 1);
                end

                if icomp == 2                            % circular RHCP/LHCP
                    out.rawTbl = table(TH, PH, M(:, 1), M(:, 2), M(:, 3), M(:, 4), 'VariableNames', {'Theta','Phi','Re_RHCP','Im_RHCP','Re_LHCP','Im_LHCP'});
                    Ercp = complex(M(:,1), M(:,2));
                    Elcp = complex(M(:,3), M(:,4));
                    Eth  = (Ercp + Elcp) ./ sqrt(2);
                    Eph  = (Ercp - Elcp) ./ (1i*sqrt(2));
                else                                     % linear Eθ/Eφ (ICOMP 1; ICOMP 3 converted above)
                    if icomp == 3, out.userData.source = 'TICRA/GRASP CUT (Ludwig-3 co/cx as Eθ/Eφ)'; end
                    out.rawTbl = table(TH, PH, M(:, 1), M(:, 2), M(:, 3), M(:, 4), 'VariableNames', {'Theta','Phi','Re_Eth','Im_Eth','Re_Eph','Im_Eph'});
                    Eth = complex(M(:,1), M(:,2));
                    Eph = complex(M(:,3), M(:,4));
                end
                out.blocks = {table(TH(:), PH(:), real(Eth(:)), imag(Eth(:)), real(Eph(:)), imag(Eph(:)), 'VariableNames', {'Theta','Phi','Re_Eth','Im_Eth','Re_Eph','Im_Eph'})};
                return;
            end

            % ---- E-field far-field files
            % Parse Header
            [nHdr, ffdParams] = app.findHeaderLines(fp);
            % Read the data
            opts = detectImportOptions(fp, FileType='text', NumHeaderLines=nHdr, Delimiter={' ','\t',',',';'}, ConsecutiveDelimitersRule='join', LeadingDelimitersRule='ignore');
            M = readmatrix(fp, opts); M = M(~all(isnan(M),2),:); % M = M(~any(isnan(M(:, 1:6)), 2), 1:6);

            % Compute complex E-fields (E_theta & E_phi)
            switch ext
                case {'FZ','UAN'} % XGTD *.uan/*.fz | Format: Theta	Phi	E_TH_dB	E_PH_dB	E_TH_deg	E_PH_deg
                    out.userData.source = sprintf('XGTD %s', ext);  % out.userData.source = compose("XGTD %s", ext);                    
                    out.rawTbl = array2table(M(:,1:6), 'VariableNames', {'Theta','Phi','E_TH_dB','E_PH_dB','E_TH_deg','E_PH_deg'});
                    TH = M(:,1);    PH = M(:,2);
                    Eth = 10.^(M(:,3)./20) .* exp(1i*deg2rad(M(:,5))); % E_TH_mag = 10^(E_TH_dB/20)
                    Eph = 10.^(M(:,4)./20) .* exp(1i*deg2rad(M(:,6))); % E_PH_mag = 10^(E_TH_dB/20)

                case 'OUT'       % TICRA/GRAP *.out | Format: THETA	PHI	POL-1,real	POL-1,imag	POL-2,real	POL-2,imag (default POL-1/POL-2 are RHCP/LHCP)
                    out.userData.source = 'TICRA/GRASP OUT';
                    out.rawTbl = array2table(M(:,1:6), 'VariableNames', {'Theta','Phi','Re_RHCP','Im_RHCP','Re_LHCP','Im_LHCP'});
                    TH = M(:,1);    PH = M(:,2);
                    Ercp = complex(M(:,3), M(:,4));
                    Elcp = complex(M(:,5), M(:,6));
                    Eth = (Ercp + Elcp) ./ sqrt(2);
                    Eph = (Ercp - Elcp) ./ (1i * sqrt(2));

                case 'FFS'       % CST *.ffs | Format: Phi	Theta	Re(E-TH)	Im(E-TH)	Re(E-PH)	Im(E-PH)
                    out.userData.source = 'CST FFS';
                    out.rawTbl = array2table(M(:,1:6), 'VariableNames', {'Phi','Theta','Re_Eth','Im_Eth','Re_Eph','Im_Eph'});
                    PH = M(:,1);    TH = M(:,2);
                    Eth = complex(M(:,3), M(:,4));
                    Eph = complex(M(:,5), M(:,6));

                case 'FFE'       % Feko *.out | Format: Theta	Phi	Re(E-TH)	Im(E-TH)	Re(E-PH)	Im(E-PH)  | Additional columns to be ignored
                    out.userData.source = 'FEKO FFE';   % v2.1: was 'CST FFS', and the Input tab had Theta/Phi swapped
                    out.rawTbl = array2table(M(:,1:6), 'VariableNames', {'Theta','Phi','Re_Eth','Im_Eth','Re_Eph','Im_Eph'});
                    TH = M(:,1);    PH = M(:,2);
                    Eth = complex(M(:,3), M(:,4));
                    Eph = complex(M(:,5), M(:,6));

                case 'FFD'       % HFSS *.FFD | Format: Re(E-TH)	Im(E-TH)	Re(E-PH)	Im(E-PH)
                    % ffdParams: 'theta','phi', 'nFreq','freq', 'isFFD'
                    out.userData.source = 'HFSS FFD';
                    assert(ffdParams.isFFD, 'readFile:ffd', 'FFD header (theta/phi ranges) not found.');
                    thU = linspace(ffdParams.theta(1), ffdParams.theta(2), ffdParams.theta(3)).'; % thUnique
                    phU = linspace(ffdParams.phi(1),   ffdParams.phi(2),   ffdParams.phi(3)).';   % phUnique
                    [TH_grid,PH_grid] = meshgrid(thU, phU);
                    TH = TH_grid(:); PH = PH_grid(:);
            
                    sepMask = isnan(M(:,1)); % "Frequency <f>" separator rows
                    fSep = M(sepMask,2);
                    freqs = [ffdParams.freq; fSep(~isnan(fSep))].';
                    D = M(~sepMask,1:4);
                    
                    nPts = numel(thU) * numel(phU);
                    assert(mod(size(D,1), nPts) == 0, 'FFD mismatch: row count does not match theta/phi grid');
                    nBlk = size(D,1) / nPts;

                    % Check if Frequency Dependent FFD (if file specify frequency(ies) or not)
                    if isempty(freqs),  freqs = NaN(1,nBlk);
                    else
                        out.userData.isDep = true;
                        % items = arrayfun(@(k,f) sprintf('Pattern %d: %.3g GHz',k,f/1e9),(1:nBlk)', freqs(:),'UniformOutput',false);
                        % app.Single_DropDown_FFD.Items = items; app.Single_DropDown_FFD.Value=items{1};
                        % app.Single_DropDown_FFD.Visible='on'; app.FFDFreqDropDownLabel.Visible='on';
                    end % numel(freqs) >= 1 || ~isempty(params.nFreq); %
                    
                    blocks = mat2cell(D, repmat(nPts, nBlk, 1), 4);
                    out.blocks = cellfun(@(M) table(TH, PH, M(:,1), M(:,2), M(:,3), M(:,4), 'VariableNames', {'Theta','Phi','Re_Eth','Im_Eth','Re_Eph','Im_Eph'}), blocks, 'UniformOutput', false);
                    out.freqs = freqs;
                    out.rawTbl = out.blocks{1};
                    return;

                otherwise, error('readFile:unsupported','Unsupported format: %s', ext);
            end
            % Generating Standard Table
            out.blocks = {table(TH(:), PH(:), real(Eth(:)), imag(Eth(:)), real(Eph(:)), imag(Eph(:)), 'VariableNames', {'Theta','Phi','Re_Eth','Im_Eth','Re_Eph','Im_Eph'})};
        end

        function T = matrixTable(~, X, fp)
            % v2.1: a θ × φ matrix X (φ along the first row, θ down the first column, corner unused; or its transpose, told by
            % θ spanning ≤ 180°) as a long table Theta, Phi, <file name>; empty if X is not one (both axes: regular angle steps)
            T = table();
            if size(X, 1) < 4 || size(X, 2) < 4, return; end
            r = X(1, 2:end).'; t = X(2:end, 1); M = X(2:end, 2:end);
            isAxis = @(a) all(isfinite(a)) && all(abs(a) <= 360) && (all(diff(a) > 0) || all(diff(a) < 0)) ...
                && max(abs(diff(a) - median(diff(a)))) <= 1e-6 + 1e-3 * abs(median(diff(a)));   % one way, one step
            if ~(isAxis(r) && isAxis(t)), return; end
            if max(r) - min(r) <= 180 && max(t) - min(t) > 180, [r, t, M] = deal(t, r, M.'); end   % θ across, φ down: transposed
            [TH, PH] = ndgrid(t, r); ok = isfinite(M(:));
            [~, name] = fileparts(fp);
            T = table(TH(ok), PH(ok), M(ok), 'VariableNames', {'Theta', 'Phi', matlab.lang.makeValidName(name)});
        end

        function setStatus(app, label, message, transient)
            % v2.1: a persistent message becomes the status line's baseline; a transient one shows for 4 s, then the
            % baseline returns (restoreStatus)
            label.Text = char(message);
            if ~transient
                label.UserData = label.Text;   % the baseline a transient message returns to
            elseif ~isempty(app.statusTimer) && isvalid(app.statusTimer)
                stop(app.statusTimer); start(app.statusTimer);   % restart the countdown
            end
        end

        function restoreStatus(app)
            % v2.1: the status timer's callback: both status lines back to their baselines
            for label = [app.Single_StatusBar, app.Cov_StatusBar]
                if isvalid(label) && ischar(label.UserData), label.Text = label.UserData; end
            end
        end

        function file = emojiIcon(~, emoji)
            % v2.1: an emoji as a figure icon: a 128 × 128 PNG with a transparent background, kept in tempdir (named by the
            % emoji's code points), so it is drawn once per machine; '' if it cannot be drawn (the figure keeps MATLAB's icon).
            % Transparency: the glyph drawn on white (W) and on black (K); per pixel W = c·a + (1 − a), K = c·a, so
            %   a = 1 − (W − K)   and   c = K / a        (W, K, c in 0..1; a: opacity)
            file = fullfile(tempdir, "APAT_icon_" + strjoin(compose('%X', double(char(emoji))), '_') + ".png");
            if isfile(file), return; end
            font = "Segoe UI Emoji";                     % Windows' color emoji font
            if ismac, font = "Apple Color Emoji"; elseif isunix, font = "Noto Color Emoji"; end
            try
                f = figure('Visible', 'off', 'Units', 'pixels', 'Position', [0 0 128 128], 'Color', 'w', ...
                    'MenuBar', 'none', 'ToolBar', 'none', 'IntegerHandle', 'off', 'HandleVisibility', 'off');
                cleanup = onCleanup(@() delete(f));
                ax = axes(f, 'Units', 'normalized', 'Position', [0 0 1 1], 'Visible', 'off', 'XLim', [0 1], 'YLim', [0 1]);
                text(ax, 0.5, 0.47, emoji, 'FontName', font, 'FontUnits', 'normalized', 'FontSize', 0.8, ...
                    'HorizontalAlignment', 'center', 'VerticalAlignment', 'middle');
                W = double(getframe(f).cdata) / 255;    % on white
                f.Color = 'k';
                K = double(getframe(f).cdata) / 255;    % on black
                a = min(max(1 - mean(W - K, 3), 0), 1);  % opacity
                c = min(K ./ max(a, eps), 1);            % color without the background
                imwrite(c, file, 'Alpha', a);
            catch
                file = '';                               % no display / no emoji font: MATLAB's icon
            end
        end

        function [nHdr,ffdParams] = findHeaderLines(app, fp)
            % Detect header lines and optionally parse FFD metadata.
            fid = fopen(fp, 'r');
            assert(fid > 0, 'Cannot open file: %s', fp);
            cleanup = onCleanup(@() fclose(fid));
            
            nHdr = 0;
            ffdParams = struct('theta',[], 'phi',[], 'nFreq',[], 'freq',[], 'isFFD',false);
            num = '[+-]?(?:\d+\.?\d*|\.\d+)(?:[eEdD][+-]?\d+)?'; % numeric regex pattern
            dataPat = ['^\s*' num '(?:[\s,]+' num '){3,}\s*$'];  % data line = first row with 4+ numbers | added comma to support CSV files
            
            while true
                pos = ftell(fid);
                line = fgetl(fid);              %OR s = regexprep(strtrim(line), '[,\s]+', ' ');   % CSV/TXT/TSV -> one format
                if ~ischar(line), break; end
                if ~isempty(regexp(line, dataPat, 'once'))
                    fseek(fid, pos, 'bof'); break;
                end
            
                % Optionally parse FFD parameters (theta/phi/frequencies/frequency)
                % f = regexp(s, '^(Frequenc(?:ies|y))\s+(\S+)', 'tokens', 'once', 'ignorecase');
                s = lower(line); %s = strtrim(strrep(lower(line), ',', ' ')); % s = regexprep(lower(line), '[,\s]+', ' ');
                v = sscanf(s, '%f').';
                if numel(v) == 3 && isempty(ffdParams.phi)
                    if isempty(ffdParams.theta),        ffdParams.theta = v; else, ffdParams.phi = v; end
                elseif startsWith(s, 'frequencies '),   ffdParams.nFreq = sscanf(s, '%*s %d');
                elseif startsWith(s, 'frequency '),     ffdParams.freq  = sscanf(s, '%*s %f');
                end
            
                nHdr = nHdr + 1;
            end
            ffdParams.isFFD = ~isempty(ffdParams.theta) && ~isempty(ffdParams.phi);
        end

        function T = normalizePattern(~, T, fastAxis)
            % Canonical sphere: Theta in [0,180], Phi in [0,360], seam closed, sorted.
            if nargin < 3 || isempty(fastAxis), fastAxis = "theta";  end
            % v2.1: elevation only when every θ is within ±90° (v2 took any negative θ as elevation: θ ∈ [−180°, 180°] became up to 270°);
            % otherwise θ past a pole (θ < 0 or θ > 180°) is the direction (360° − θ, φ + 180°), where θ̂ and φ̂ point the other way
            if any(T.Theta < 0) && all(abs(T.Theta) <= 90), T.Theta = 90 - T.Theta; end   % [-90,90] -> [0,180] | elevation → theta
            T.Theta = mod(T.Theta, 360);
            fold = T.Theta > 180;
            T.Theta(fold) = 360 - T.Theta(fold);  T.Phi(fold) = T.Phi(fold) + 180;
            if ismember('Re_Eth', T.Properties.VariableNames), T{fold, 3:6} = -T{fold, 3:6}; end   % E-fields: both components change sign
            T.Theta = round(T.Theta, 6);                            % merges float noise (89.9999999 and 90)
            T.Phi   = round(mod(T.Phi, 360), 6);                    % [-180,180] -> [0,360] | Wrap Azimuth onto the canonical circle: remap [-180,0) → [180,360)
            T.Phi(T.Phi >= 360) = 0;                                % 359.9999999 rounded to 360 is 0
            
            % Remove duplicate
            % T = T(unique([T.Theta,T.Phi], 'rows', 'stable'), :);  % Remove duplicate angular samples %OR [~, ia] = unique([T.Theta, T.Phi], 'rows','stable'); || [~, ia] = unique(T{:, {'Theta','Phi'}}, 'rows', 'stable'); >> %T       = T(ia, :);         % remove duplicate phi=180 rows
            [~, ia] = unique(T{:, {'Theta','Phi'}}, 'rows', 'stable');   
            T = T(ia,:);

            % v2.1: a pole sampled at some φ only (e.g. once) gets the other φ from its first sample; E-fields are
            % re-expressed in each φ's θ̂/φ̂ (at θ = 0°: θ̂ = (cos φ, sin φ, 0); at 180°: (−cos φ, −sin φ, 0); φ̂ = (−sin φ, cos φ, 0))
            pU = unique(T.Phi);
            for pole = [0 180]
                k = find(T.Theta == pole);
                if isempty(k) || numel(k) == numel(pU), continue; end
                miss = setdiff(pU, T.Phi(k)); s0 = T(k(1), :);
                add = repmat(s0, numel(miss), 1); add.Phi = miss;
                if ismember('Re_Eth', T.Properties.VariableNames)
                    c = cosd(pole); f = s0.Phi;
                    E = complex(s0.Re_Eth, s0.Im_Eth); F = complex(s0.Re_Eph, s0.Im_Eph);
                    Ex = c * E * cosd(f) - F * sind(f); Ey = c * E * sind(f) + F * cosd(f);   % the pole's field, x and y
                    Et = c * (Ex * cosd(miss) + Ey * sind(miss)); Ep = -Ex * sind(miss) + Ey * cosd(miss);
                    add{:, {'Re_Eth', 'Im_Eth', 'Re_Eph', 'Im_Eph'}} = [real(Et), imag(Et), real(Ep), imag(Ep)];
                end
                T = [T; add]; %#ok<AGROW>
            end
        
            % Close the spherical seam: copy Phi=0 to Phi=360
            if max(T.Phi) < 360  %OR% if max(T.Phi) ~= 360 % if ~any(T.Phi == 360) % if T.Phi(1) < 0
                seam        = T(T.Phi == 0, :);                    % select phi=0 rows (logical index) | T0
                seam.Phi(:) = 360;                                 % closing seam at 360°
                T = [T; seam];
            end
        
            % Canonical sort order
            % vars = {'Phi','Theta'}; if fastAxis == "phi", vars = fliplr(vars); end; T = sortrows(T, vars);
            T = sortrows(T,{'Phi','Theta'});                                % Phi slow, Theta varying fast.
            if fastAxis == "phi",   T = sortrows(T, {'Theta','Phi'}); end   % Theta slow, Phi varying fast.

            % v2.1: only an even, complete θ/φ grid is an antenna pattern: one θ step, one φ step, φ all around (0° to 360° with
            % the seam), every θ/φ pair once. Anything else is refused here, so no later step has to handle uneven grids.
            t = unique(T.Theta); p = unique(T.Phi);
            even = @(a) numel(a) > 1 && max(abs(diff(a) - (a(2) - a(1)))) <= 1e-6;
            assert(numel(t) >= 3 && numel(p) >= 4 && even(t) && even(p) && p(1) == 0 && p(end) == 360 && height(T) == numel(t) * numel(p), 'APAT:Grid', ...   % ≥ 3 θ, ≥ 3 φ planes + seam
                ['Not an even, complete antenna pattern grid: θ %g° to %g° (%d values), φ %g° to %g° (%d values), %d samples. ' ...
                'APAT needs one θ step, one φ step, φ all around and every θ/φ pair.'], t(1), t(end), numel(t), p(1), p(end), numel(p), height(T));
        end

        function selectBlock(app, k)
            % Make FFD block 'k' the active pattern
            Block = app.ffdBlocks{k};
            if app.srcUD.isDep, app.rawTbl = Block; end
            stdT = app.normalizePattern(Block);
            stdT.Properties.UserData = app.srcUD;
            app.stdTbl = stdT;
        end

        function refresh(app)
            % Single processing pipeline: process → resample → tables → plots
            [app.patTbl, app.uanTbl, info] = app.processPattern(app.stdTbl, app.getParam());
            app.POB = info.POB; app.POBth = info.POBth; app.POBph = info.POBph;
            app.maxE = info.maxE; app.polLabel = info.pol;
            if strcmp(app.Single_DropDown_RxPol.Value, 'Auto') && ~strcmp(info.sense, 'n/a')
                app.Single_DropDown_RxPol.Value = info.sense;   % v2.1: Auto ('Same as Ra') shows the sense it resolved to
            end
            app.updateStep();
            app.applyStep();
            app.updateComponentItems();
            app.detectOrientation(app.viewTbl); % app.detectOrientation(app.patTbl);
            app.Cov_DropDown_Orientation.Value = app.boresight;
            app.Cov_DropDown_OrientationValueChanged();
            app.updateTables();
            app.updateMetadata();
            app.initRanges();
            app.plotPattern();
            % app.plotCut();
            app.Single_Switch_EHplaneValueChanged();

            % reveal post-load UI
            set([app.Single_Panel_Rect, app.Single_Export_Output, app.Single_Panel_fullPattern, app.Single_Panel_plotControl], 'Visible', 'on');
            set([app.Single_Spinner_Rw, app.Single_Spinner_Loss, app.Single_Button_Coverage], 'Visible', 'on');
            set([app.IncidentWaveARRwPLFLabel, app.LossindBLabel], 'Visible', 'on');
            app.showPowerControls();   % v2.1: Tx power and distance only with the columns that use them
            set([app.Cov_Spinner_XMinLabel, app.ThreshLabel], 'Enable', 'on');
            set([app.Cov_Spinner_queryCov, app.Cov_Spinner_queryThresh, app.Cov_Button_queryCov, app.Cov_Button_queryThresh], 'Enable', 'on');
            % set([app.Cov_Spinner_queryCov, app.Cov_Spinner_queryThresh, app.Cov_Button_queryCov, app.Cov_Button_queryThresh], 'Visible', 'on');
            app.Single_Export_UAN.Visible = ~app.srcUD.isGainOnly;
            set([app.RxPolLabel, app.Single_DropDown_RxPol, app.Single_Button_Reset], 'Visible', 'on', 'Enable', 'on');   % v2.1: were never shown
            gain = ~app.srcUD.isGainOnly;
            set([app.CheckBox_Er, app.CheckBox_El, app.Single_DropDown_cutField], 'Enable', gain);
        end

        function param = getParam(app)
            param = struct('Loss_dB', app.Single_Spinner_Loss.Value, 'RxMode', string(app.Single_DropDown_RxPol.Value), 'RxAR_dB', app.Single_Spinner_Rw.Value);
            param.LossMag = 10 .^(param.Loss_dB/20);

            % Pt = 1; % Transmit power in Watts (Specify the transmit power)
            switch app.Single_DropDown_Pt.Value %powerUnit
                case 'dBm',     param.Pt_dBW = app.Single_Spinner_Pt.Value - 30; % dBm to dBW conversion % powerInDB = 10 * log10(powerInWatts);               % Convert Watts to dB
                case 'Watts',   param.Pt_dBW = 10 * log10(app.Single_Spinner_Pt.Value); % Watts to dBW conversion % powerInWatts = 10^((powerValue - 30) / 10); % Convert from dBm to Watts
                otherwise,      param.Pt_dBW = app.Single_Spinner_Pt.Value; % case 'dBW' - default unit, power already in dBW
            end

            param.R_m = max(app.Single_Spinner_R.Value, eps); % Distance in meters - default Range/Distance = 1m 
            if strcmp(app.Single_DropDown_R.Value, 'km'), param.R_m = param.R_m * 1000; end % Distance in meters.
        end

        function [patT, uanT, info] = processPattern(~, stdT, param)
            % Full pattern processing: E-fields → gains, AR, PLF, EIRP, PFD, E-field
            uanT = table.empty;
            info = struct('POB', NaN, 'POBth', NaN, 'POBph', NaN, 'maxE', NaN, 'pol', 'n/a', 'sense', 'n/a');

            if stdT.Properties.UserData.isGainOnly
                patT = stdT;
                [info.POB, i] = max(stdT{:, 3});
                info.maxE = info.POB; info.POBth = stdT.Theta(i); info.POBph = stdT.Phi(i);
                return;
            end

            % Calculate E-fields components
            Eth = complex(stdT.Re_Eth, stdT.Im_Eth) .* param.LossMag;
            Eph = complex(stdT.Re_Eph, stdT.Im_Eph) .* param.LossMag;
            Ercp = (Eth + 1i * Eph) / sqrt(2);                       % RHCP
            Elcp = (Eth - 1i * Eph) / sqrt(2);                       % LHCP

            [magEth, magEph] = deal(abs(Eth), abs(Eph));
            [magErcp, magElcp] = deal(abs(Ercp), abs(Elcp));

            % Calculate Total Gain
            Etot_dB = 10 * log10(max(magEth.^2 + magEph.^2, eps^2)); % v2.1: floored like the components (v2: −Inf at nulls) | <- simplified form | Et = sqrt(|Eth|^2 + |Eph|^2) -> Et_dB = 20*log10(sqrt(magEth.^2 + magEph.^2))

            % Calculate Axial Ratio: AR = (Major/Minor) = (|E1| + |E2|)/(|E1| - |E2|)  |  +dB → RHCP-sense, -dB → LHCP-sense, 250 dB cap
            % AR = (magErcp + magElcp) ./ max(abs(magErcp - magElcp), 1e-12);
            AR = (magErcp + magElcp)./(magErcp - magElcp); % AR = (Ercp_mag + Elcp_mag)./max(Ercp_mag - Elcp_mag), 1e-12);
            AR (magErcp == magElcp) = sqrt(10)*1e+12; % Handle AR edge cases (linear), to be +250dB when converted to dB | v2.1: was sqrt(10)/1e+13 → −250 dB (AR < 0 dB is impossible)
            AR_dB = 20.*log10(abs(AR)).*sign(AR);

            % Polarization Loss factor vs incident wave of AR=RxAR_dB (worst-case tilt)
            switch param.RxMode % waveSense
                case "RHCP", waveSense =  1;
                case "LHCP", waveSense = -1;
                otherwise,   waveSense = 2 * (mean(magErcp) > mean(magElcp)) - 1;   % auto: dominant sense
            end
            info.sense = 'LHCP'; if waveSense > 0, info.sense = 'RHCP'; end   % v2.1: the sense used (Auto shows it in the Rw Sense selector)
            Ra = AR; % axial ratio of Antenna (Receiving Antenna 'a')
            Rw = waveSense * 10.^(param.RxAR_dB / 20);  % axial ratio of Wave (Incident Wave 'w')
            dTau = 90; % relative tilt angle (Δτ = τa-τw) set to 90 for max loss (worst-case orientation mismatch)
            PLF_dB = 10 * log10(0.5 + (4 * Ra.*Rw + (Ra.^2 - 1) .* (Rw.^2 - 1) .* cosd(2 * dTau)) ./ (2 * (Ra.^2 + 1) .* (Rw.^2 + 1))); % PLF = @(Rw) 10*log10(0.5 + (4*Ra.*Rw + (Ra.^2 - 1).*(Rw.^2 - 1).*cosd(2*dTau))./(2*(Ra.^2 + 1).*(Rw.^2 + 1))); %

            EIRP_dBW = param.Pt_dBW + Etot_dB;
            EIRP_W   = 10.^(EIRP_dBW / 10); % Watts
            PFD      = EIRP_W ./ (4 * pi * param.R_m^2);                 % W/m^2   % PFD = EIRP ./ (4 * pi * R.^2); % PFD = (Pin .* 10.^(dataOut.E_Total_dB/10)) ./ (4 * pi * R^2);
            Efield   = sqrt(30 * EIRP_W) ./ param.R_m;                   % V/m  % E_field = sqrt(120 * pi * PFD); %V/m % E_field = sqrt(30 * Pin .* 10.^(dataOut.E_Total_dB/10)) ./ R;

            % Form processing results data table
            patT = stdT(:, {'Theta', 'Phi'});
            patT.E_Total_dB           = Etot_dB;
            patT.AR_dB                = AR_dB;
            patT.E_RCP_dB             = 20 * log10(max(magErcp, eps));
            patT.E_LCP_dB             = 20 * log10(max(magElcp, eps));
            patT.PLF_dB               = PLF_dB;
            patT.Gain_PolCorrected_dB = Etot_dB + PLF_dB;
            patT.E_TH_dB              = 20 * log10(max(magEth, eps));
            patT.E_PH_dB              = 20 * log10(max(magEph, eps));
            patT.E_TH_Phase           = rad2deg(angle(Eth));
            patT.E_PH_Phase           = rad2deg(angle(Eph));
            patT.E_RCP_Phase          = rad2deg(angle(Ercp));
            patT.E_LCP_Phase          = rad2deg(angle(Elcp));
            patT.EIRP_dBW             = EIRP_dBW;
            patT.PFD_Wm2              = PFD;
            patT.E_field_Vm           = Efield;
            patT.Properties.UserData  = stdT.Properties.UserData;

            [info.POB, i] = max(Etot_dB);
            info.POBth = patT.Theta(i); info.POBph = patT.Phi(i);
            info.maxE  = max(max(patT.E_TH_dB), max(patT.E_PH_dB));

            
            % if gt(mean(patT.E_RCP_dB),mean(patT.E_LCP_dB)), pol='RHCP-Polarized'; else, pol='LHCP-Polarized'; end

            mainBeam = Etot_dB >= info.POB - 3;
            meanAR = mean(abs(AR(mainBeam)), 'omitnan');
            % meanPower = mean([magRcp(mainBeam).^2, magLcp(mainBeam).^2, magTheta(mainBeam).^2, magPhi(mainBeam).^2], 1, 'omitnan');
            meanPower = struct('RCP', mean(magErcp(mainBeam).^2, 'omitnan'), 'LCP', mean(magElcp(mainBeam).^2, 'omitnan'), ...
                'Theta', mean(magEth(mainBeam).^2, 'omitnan'), 'Phi', mean(magEph(mainBeam).^2, 'omitnan'));
            if meanAR > 20
                if meanPower.Theta >= meanPower.Phi
                    info.pol = 'Linear (Vertical)';
                else
                    info.pol = 'Linear (Horizontal)';
                end
            % else, circularLabels = {'LHCP', 'RHCP'}; info.pol = circularLabels{1 + (meanRcp >= meanLcp)};
            elseif meanPower.RCP >= meanPower.LCP
                info.pol = 'Circular (RHCP)';
            else
                info.pol = 'Circular (LHCP)';
            end

            % UAN export Table (use ismember to preserve the step or at least 1-degree step in case step is less than 1-deg)
            % uanTbl = table(dataIn.Theta, dataIn.Phi, round(E_TH_dB, 5), round(E_PH_dB, 5), round(E_TH_deg, 5), round(E_PH_deg, 5)); % uanTbl = T(ismember(T.Theta, (0:180)) & ismember(T.Phi, (0:360)), :); app.uanTbl = stdT(ismember(stdT.Theta, (0:180)) & ismember(stdT.Phi, (0:360)), 1:2);
            % UAN export table (integer-degree subset, XGTD theta/phi format)
            % v2.1: whole degrees within 1e-6° (v2's ismember dropped rows whose angle carried float noise, e.g. 0.1° steps)
            m = abs(stdT.Theta - round(stdT.Theta)) < 1e-6 & abs(stdT.Phi - round(stdT.Phi)) < 1e-6;
            uanT = table(round(stdT.Theta(m)), round(stdT.Phi(m)), round(patT.E_TH_dB(m), 5), round(patT.E_PH_dB(m), 5), round(patT.E_TH_Phase(m), 5), round(patT.E_PH_Phase(m), 5), 'VariableNames', {'Theta','Phi','E_TH_DB','E_PH_DB','E_TH_DG','E_PH_DG'});
        end

        function detectOrientation(app, T)
            % Gain x solid-angle weighted mean beam direction → closest principal axis
            % Gain Weighted based (assess/compare conical coverage on each Principal axes, weighted by Gain)
            % Detect Boresight Principal Axes Orientation using Conical Coverage (applying Spherical Law of Cosine)

            %Axes % {'+X','-X','+Y', '-Y','+Z','-Z'}; % [90,0; 90,180; 90,90; 90,270; 0,0; 180,0];

            % % Angular distance to cone using Spherical Law of Cosines: cos(α) = cos(θ)cos(θ_cone) + sin(θ)sin(θ_cone)cos(φ - φ_cone)
            % cos_angle_cone = cos(th) .* cos(th_cone) + sin(th) .* sin(th_cone) .* cos(ph - ph_cone);
            % angle_to_cone = acos(cos_angle_cone);
            % 
            % % Cone weighted mask: 1 for full, 0 for outside
            % weight_cone = angle_to_cone <= cone_ang;
            % weight_cone = double(weight_cone);

            % Weighted solid angle 
            % Omega_cone = sum(solid_angle .* weight_cone, 'all');

            % G_omega = gain_linear .* solid_angle;
            % G_Omega_cone = sum(G_omega .* weight_cone, 'all');

            % Boresight detection (transparent cone-captured-energy method, vectorized).
            % score(j) = sum_i  [ G(i) * dOmega(i) * 1( angDis(i,j) <= coneAng ) ]
            % score(j) = sum_i W(i) * 1(d(i,j) <= coneAng)

            % if ismember('ETotaldB', T.Properties.VariableNames), gdB = T.ETotaldB;  else, gdB = T.(T.Properties.VariableNames{3}); end
            % if ismember('E_Total_dB', T.Properties.VariableNames), gdB = T{:, 3};  else, gdB = app.viewTbl.(app.comp()); end
            % v2.1: the total gain (a gain table: its first column), not comp(), which could name a column T lacks
            if ismember('E_Total_dB', T.Properties.VariableNames), gdB = T.E_Total_dB; else, gdB = T{:, 3}; end
            

            % Total weight per sample: (linear gain, normalized) × (solid-angle factor)
            dOmega = app.solidAngle(T.Theta, T.Phi);   % v2.1: each cell's solid angle (v2: sinθ·Δθ·Δφ from the first two grid lines)
            gLin = 10.^((gdB - max(gdB))/10);
            W = gLin .* dOmega; % Weight per sample (normalized linear gain × solid angle)
            W(T.Phi >= 360) = 0;  % v2.1: the φ = 360° seam copy repeats φ = 0°: counted once

            % Candidate principal axes [Theta Phi] in degrees
            ax = struct('Label', {{'+Z','-Z','+X','-X', '+Y','-Y'}}, ...
                        'Theta', [    0, 180,  90,  90,   90,  90], ...
                        'Phi',   [    0,   0,   0, 180,   90, 270]);

            % Detection cone half-angle (deg) — tune as desired (e.g., 30–60)
            coneAng = 45;

            % 4. Angular distance to each candidate axis (using Spherical Law of Cosines → cos(angular separation) for all axes) (Nx6)
            % cosD(i,j) = cos( angular distance between sample i and axis j )
            cosAng = cosd(T.Theta).*cosd(ax.Theta) + sind(T.Theta).*sind(ax.Theta).*cosd(T.Phi - ax.Phi);
            angDis = acosd(cosAng);            % Nx6

            % 6) Cone mask + captured-energy score (1x6)
            inCone = angDis <= coneAng;  % Nx6 logical     % Cone masks
            % score = arrayfun(@(k) sum(W(inCone(:,k))), 1:numel(ax.Label)); % We can add 'omitnan', but our data shouldn't have NaN values! So it happens we need to capture that and figure out it happened!
            % score = cellfun(@(m) sum(W(m)), num2cell(inCone, 1));
            % score = sum(W .* double(inCone), 1); %score  = sum(W .* inCone, 1);          % 1x6, sums masked weights per axis
            score  = W.' * double(inCone);     % Captured weighted energy per cone ([1×N]⋅[N×6] = 1×6) % Matrix multiplication * contains an implicit summation

            [~, idxBest] = max(score);
            app.boresight = ax.Label{idxBest};
        end

        function updateStep(app)
            thU = unique(app.patTbl.Theta);
            if numel(thU) > 1, app.step = thU(2) - thU(1); else, app.step = 1; end
            orig = sprintf('STEP: %g%c', app.step, char(176)); %'°' % native/original step value
            app.Single_DropDown_step.Items = {orig, ['STEP: 1' char(176)]};
            app.Single_DropDown_step.Value = orig;
            show = app.step ~= 1;                       % offer down/up-sampling to 1 deg
            app.Single_DropDown_step.Visible = show;
            app.Single_DropDown_step.Enable  = show;
            app.Single_DropDown_cutValue.Step = max(app.step, 1);
        end

        function applyStep(app)
            T = app.patTbl;
            if strcmp(app.Single_DropDown_step.Value, ['STEP: 1' char(176)]) && app.step ~= 1
                if app.step < 1                          % down-sample: keep integer degrees
                    T = T(ismember(T.Theta, 0:180) & ismember(T.Phi, 0:360), :);
                else                                     % up-sample: bilinear to 1 deg
                    T = app.resample1deg(T);
                end
            end
            T.Properties.UserData = app.patTbl.Properties.UserData;
            app.viewTbl = T;
        end

        function R = resample1deg(app, T)
            [thU, phU, ~] = app.gridComp(T, T.Properties.VariableNames{3});
            [PHq, THq] = meshgrid(0:360, 0:180);
            R = table(THq(:), PHq(:), 'VariableNames', {'Theta', 'Phi'});
            [PH, TH] = meshgrid(phU, thU);
            vars = T.Properties.VariableNames;
            for k = 3:numel(vars)
                [~, ~, Z] = app.gridComp(T, vars{k});
                Zi = interp2(PH, TH, Z, PHq, THq, 'linear');
                R.(vars{k}) = Zi(:);
            end
            R = sortrows(R, {'Phi', 'Theta'});
        end

        function [thU, phU, Z] = gridComp(~, T, col)
            thU = unique(T.Theta); phU = unique(T.Phi);
            Z = nan(numel(thU), numel(phU));
            [~, iTh] = ismember(T.Theta, thU);
            [~, iPh] = ismember(T.Phi, phU);
            Z(sub2ind(size(Z), iTh, iPh)) = T.(col);
        end
        
        function updateComponentItems(app)
            app.setComponentItems(app.Single_DropDown_Component, app.viewTbl);
        end

        function setComponentItems(~, dd, T)
            % v2.1: a Component selector's items: the dB components of T under their display names (v2 replaced the names by the
            % column keys after a load, and the Coverage list offered phases, EIRP, PFD and V/m columns); a gain file: its own columns.
            % The previous choice is kept when T has it, else E_Total_dB, else the first.
            keys   = {'E_Total_dB', 'E_TH_dB', 'E_PH_dB', 'E_RCP_dB', 'E_LCP_dB', 'AR_dB', 'Gain_PolCorrected_dB'};
            labels = {'Total Gain', 'Etheta Gain', 'Ephi Gain', 'RHCP Gain', 'LHCP Gain', 'Axial Ratio', 'Polarized Gain'};
            vars = T.Properties.VariableNames; ud = T.Properties.UserData;
            if isstruct(ud) && isfield(ud, 'isGainOnly') && ud.isGainOnly   % a gain table: its own columns
                cols = vars(3:end); [named, at] = ismember(cols, keys);
                names = cols; names(named) = labels(at(named));   % a column named as a component: under that component's name
                [keys, labels] = deal(cols, names);
            else
                ok = ismember(keys, vars); keys = keys(ok); labels = labels(ok);
            end
            prev = dd.Value;
            dd.Items = labels; dd.ItemsData = keys;
            if ismember(prev, keys),             dd.Value = prev;
            elseif ismember('E_Total_dB', keys), dd.Value = 'E_Total_dB';
            else,                                dd.Value = keys{1};
            end
        end

        function s = compLabel(app, key)
            % v2.1: display name of component KEY (default: the selected one), as the Component selector shows it (e.g. 'Total
            % Gain'); a gain file's own column: its name, underscores escaped for the TeX titles
            if nargin < 2, key = app.comp(); end
            keys   = {'E_Total_dB', 'E_TH_dB', 'E_PH_dB', 'E_RCP_dB', 'E_LCP_dB', 'AR_dB', 'Gain_PolCorrected_dB'};
            labels = {'Total Gain', 'Etheta Gain', 'Ephi Gain', 'RHCP Gain', 'LHCP Gain', 'Axial Ratio', 'Polarized Gain'};
            k = strcmp(keys, key);
            if any(k), s = labels{k}; else, s = strrep(char(key), '_', '\_'); end
        end

        function c = comp(app)
            % The main tab's component (v2.1: v2 returned the Coverage tab's while that tab was selected, which need not be a column
            % of the main pattern)
            c = app.Single_DropDown_Component.Value;
        end

        function updateTables(app)
            T = app.viewTbl;
            app.ColumnAll = T.Properties.VariableNames;
            app.ColumnNames = app.ColumnAll(3:end);

            app.Single_Table_DataIn.Data = app.rawTbl;
            app.Single_Table_DataIn.ColumnName = app.rawTbl.Properties.VariableNames;
            app.Single_Table_DataIn.RowName = 'numbered';
            app.Single_Table_DataIn.Visible = 'on';

            % column filter dropdown (check-mark multi-select)
            dd = app.Single_DropDown_output;
            dd.Items = [{'--- column filter ---'}, app.ColumnNames]; % char(8212)
            dd.ItemsData = 0:numel(app.ColumnNames);
            checked = true(1, numel(app.ColumnNames));
            hideByDef = {'E_TH_dB','E_PH_dB','E_TH_Phase','E_PH_Phase','E_RCP_Phase','E_LCP_Phase', 'EIRP_dBW','PFD_Wm2','E_field_Vm'};
            checked(ismember(app.ColumnNames, hideByDef)) = false;
            dd.UserData = checked; dd.Value = 0; dd.Visible = 'on';
            app.filterOutput();

            app.Single_Table_DataOut.RowName = 'numbered';
            app.Single_Table_DataOut.Visible = 'on';
            app.Single_tabData.Visible = 'on';
        end

        function updateMetadata(app)
            % v2.1: θ/φ symbols, φ step, rows only when they apply (Frequencies, Table format, field rows), the POB
            % with its direction, and dB values with 2 decimals; angles compact (≤ 2 decimals, trailing zeros dropped)
            T = app.viewTbl; thU = unique(T.Theta); phU = unique(T.Phi);
            num = @(x) regexprep(sprintf('%.2f', x), '\.?0+$', '');                       % 90, 0.25, 1.5
            span = @(a) sprintf('[%s°, %s°] / %s°', num(min(a)), num(max(a)), num(min(diff(a))));
            rows = {'Source format', app.srcUD.source};
            if ~isempty(app.srcUD.format)   % the Format a 6-column table is read with
                rows(end + 1, :) = {'Table format', app.Single_DropDown_Format.Items{strcmp(app.Single_DropDown_Format.ItemsData, app.srcUD.format)}};
            end
            rows = [rows; {
                'File',                 app.fileName
                'Samples',              sprintf('%d  (θ: %d × φ: %d)', height(T), numel(thU), numel(phU))
                'θ range / step',       span(thU)
                'φ range / step',       span(phU)}];
            f = app.freqs(isfinite(app.freqs));
            if ~isempty(f), rows(end + 1, :) = {'Frequencies', strjoin(compose('%.4g GHz', f(:)' / 1e9), ', ')}; end
            rows(end + 1, :) = {'Boresight axis', app.boresight};
            if ~app.srcUD.isGainOnly   % field rows
                [value, k] = max([T.E_TH_dB; T.E_PH_dB]); i = mod(k - 1, height(T)) + 1;
                names = ["Eθ", "Eφ"];
                rows = [rows; {
                    'Polarization',             app.polLabel
                    'Max E-field component',    sprintf('%s %.2f dB @ [%s°, %s°]', names(1 + (k > height(T))), value, num(T.Theta(i)), num(T.Phi(i)))}];
            end
            rows(end + 1, :) = {'Peak gain (POB)', sprintf('%.2f dB @ [%s°, %s°]', app.POB, num(app.POBth), num(app.POBph))};
            % v2.1: −3 dB beamwidth of the total gain (a gain file: its first column) in the boresight's E- and H-plane
            col = T.Properties.VariableNames{3}; if ismember('E_Total_dB', T.Properties.VariableNames), col = 'E_Total_dB'; end
            txt = {'n/a', 'n/a'};
            for p = 1:2
                [type, val] = app.principalPlane(p == 1);
                [ang, C] = app.cutData(type, val, {col});
                bw = app.hpbw(ang, C);
                if isfinite(bw), txt{p} = sprintf('%.1f°', bw); end
            end
            rows(end + 1, :) = {'HPBW E-plane / H-plane', [txt{1} ' / ' txt{2}]};
            app.Single_Table_metadata.Data = cell2table(rows, 'VariableNames', {'Property', 'Value'});
            app.Single_Table_metadata.ColumnName = {'Property', 'Value'};
            app.Single_Table_metadata.ColumnWidth = {200, 'auto'};
        end

        function initRanges(app)
            % v2.1: a 50-dB window under the total-gain peak rounded up to 5 dB (a gain file: its shown column);
            % axial ratio: ±30 dB. (v2: 0.1–99.9 percentiles, so a pattern spanning less than 50 dB got a narrower window.)
            g = app.viewTbl.(app.comp());
            if ismember('E_Total_dB', app.viewTbl.Properties.VariableNames), g = app.viewTbl.E_Total_dB; end
            bounds = ceil(max(g) / 5) * 5 + [-50 0];
            if strcmp(app.comp(), 'AR_dB'), bounds = [-30 30]; app.onRangeUIChanged(bounds, 0, "full", false); return; end
            app.onRangeUIChanged(bounds, 0, "all", false); % syncRange: numeric input => init/reset path (both sides updated) | % applyNow=false because plotPattern/plotCut redraw right after loading
        end

        function onRangeUIChanged(app, inputVal, mode, scope, applyNow)
            % modes: 0= | 1= | 2=
            if nargin < 5, applyNow = true; end
            scope = string(scope);

            hardBounds = [-250 100];
            gap        = 1;

            %-------------------- GLOBAL (init/apply) --------------------
            if scope == "all"
                lim = clampSpan(inputVal, hardBounds);
                syncSpinners(app.Single_Plot_Cmin, app.Single_Plot_Cmax, lim);  % global masters
                app.onRangeUIChanged(lim, 0, "full", applyNow);
                app.onRangeUIChanged(lim, 0, "cut",  applyNow);
                return
            end

            %-------------------- Resolve scope --------------------
            switch scope
                case "full"
                    cfg.sliders        = app.FullRangeSliders;
                    cfg.spinnerMin     = app.FullMinRangeSpinners;
                    cfg.spinnerMax     = app.FullMaxRangeSpinners;
                    cfg.targetPlots    = app.FullRangePlotTargets;
                    cfg.selectedRange  = app.ctrLim;
                case "cut"
                    cfg.sliders        = app.CutRangeSliders;
                    cfg.spinnerMin     = app.CutMinRangeSpinners;
                    cfg.spinnerMax     = app.CutMaxRangeSpinners;
                    cfg.targetPlots    = app.CutRangePlotTargets;
                    cfg.selectedRange  = app.cutLim;
            end

            bounds        = clampSpan(cfg.sliders(1).Limits, hardBounds); % hidden track
            selectedRange = clampSpan(cfg.selectedRange, bounds);         % selection

            %-------------------- Update model --------------------
            if isempty(mode)
                selectedRange = clampSpan(inputVal, bounds);

            elseif mode == 0
                bounds        = clampSpan(inputVal, hardBounds);
                selectedRange = bounds;

            elseif mode == 1 || mode == 2
                lo = [hardBounds(1),          selectedRange(1) + gap];
                hi = [selectedRange(2) - gap, hardBounds(2)];

                selectedRange(mode) = min(max(double(inputVal), lo(mode)), hi(mode));
                bounds = [min(bounds(1), selectedRange(1)), max(bounds(2), selectedRange(2))]; % expand outward only (do NOT shrink)
                selectedRange = clampSpan(selectedRange, bounds);
            end

            %-------------------- Sync UI --------------------
            set(cfg.sliders, 'Limits', hardBounds, 'Value', selectedRange, 'Limits', bounds);
            syncSpinners(cfg.spinnerMin, cfg.spinnerMax, selectedRange);

            % Persist
            if scope == "full", app.ctrLim = selectedRange; else, app.cutLim = selectedRange; end

            % Apply to plots
            if applyNow && ~isempty(app.viewTbl)
                for k = 1:size(cfg.targetPlots,1)
                    set(cfg.targetPlots{k,1}, cfg.targetPlots{k,2}, selectedRange);
                end
                if scope == "full", app.applyTicks(); end   % v2.1: colorbar ticks follow the new limits
                drawnow limitrate
            end

            %==================== Helpers ====================
            function syncSpinners(spMin, spMax, sel)
                set([spMin(:); spMax(:)], 'Limits', hardBounds);
                set(spMin, 'Value', sel(1), 'Limits', [hardBounds(1), sel(2)-gap]);
                set(spMax, 'Value', sel(2), 'Limits', [sel(1)+gap, hardBounds(2)]);
            end

            function outVals = clampSpan(inputVals, lim)
                lo = lim(1); hi = lim(2);
                inputVals  = double(inputVals(:).');

                if numel(inputVals) < 2 || any(~isfinite(inputVals(1:2)))
                    outVals = [lo hi];
                else
                    outVals = sort(inputVals(1:2));
                    outVals = [max(lo,outVals(1)), min(hi,outVals(2))];
                end
                if diff(outVals) < gap
                    if outVals(1) + gap <= hi, outVals(2) = outVals(1) + gap;
                    else,                      outVals(1) = outVals(2) - gap;
                    end
                end
            end
        end

        function plotPattern(app)
            % plot pattern!
            % For 3D Spherical Plot & Polar/Magnitude Plot, we need turn-off the axes/box (no background), and instead show/draw XYZ principal axes (X in Red, Y in Green, and Z in Blue) with XYZ labels & arrow-heads and angels indications (θ=0 at +Z, φ=0 at +X, and φ=90 at +Y).
            
            % We need to properly handle the colorbar limit properly to avoid spike, we need to determine true limits, ex:
            % cMax = prctile(component, 99.9);
            % cMin = prctile(component, 0.1);
            % cMin = max(gMax - 50, cMin); % 50-dB maximum dynamic range
            % % lim = [gMin gMax];
            app.drawContour();
            app.drawFisheye();
            app.drawSph();
            app.drawPol3();
            app.drawRect3();
            app.applyTicks();   % v2.1: colorbar ticks every Colorbar step
            app.applyGrid();    % v2.1: Show Grid
        end

        function map = compMap(app)
            % v2.1: color map of the shown component: axial ratio blue (LHCP) – white (linear) – red (RHCP), 
            % centered on 0 dB by its ±30 dB default range; anything else jet
            map = jet(256);
            if strcmp(app.comp(), 'AR_dB'), map = interp1([-1 0 1], [0 0 1; 1 1 1; 1 0 0], linspace(-1, 1, 256)); end
        end

        function applyTicks(app)
            % v2.1: colorbar ticks of the full-pattern plots: both color limits and every multiple of "Colorbar step" between
            % them (v2 computed the step and never used it); more than 60 ticks: MATLAB's own. The color map stays continuous.
            stp = max(app.Single_Plot_Cstep.Value, 0.5);
            for ax = {app.Single_Axes_Ctr, app.Single_paxPattern, app.Single_Axes_3dSph, app.Single_Axes_3dPol, app.Single_Axes_3dRect}
                cb = ax{1}.Colorbar;
                if isempty(cb) || ~isvalid(cb), continue; end
                lim = ax{1}.CLim;
                t = unique([lim(1), stp * (ceil(lim(1) / stp - 1e-9):floor(lim(2) / stp + 1e-9)), lim(2)]);
                if numel(t) > 60, cb.TicksMode = 'auto'; else, cb.Ticks = t; end
            end
            app.shadeGrids([app.Single_Axes_3dSph, app.Single_Axes_3dPol, app.Single_Axes_3dRect]);   % v2.1: grid lines follow the color range
        end

        function applyGrid(app)
            % v2.1: Show Grid (Plot Controls) on the contour, polar-contour, 3D-surface and cut plots, drawn over the data
            on = matlab.lang.OnOffSwitchState(app.Single_CheckBox_grid.Value);
            set([app.Single_Axes_Ctr, app.Single_Axes_3dRect, app.Single_AxesRect], 'XGrid', on, 'YGrid', on, 'Layer', 'top');
            app.Single_Axes_3dRect.ZGrid = on;
            set([app.Single_paxPattern, app.Single_paxCut], 'ThetaGrid', on, 'RGrid', on, 'Layer', 'top');   % radial tick labels on top too
            set(findobj(app.UIFigure, 'Tag', 'APAT_Grid'), 'Visible', on);   % the lines on the 3-D surfaces
        end

        function drawFisheye(app)
            if isempty(app.viewTbl), return; end
            [thU, phU, Z] = app.gridComp(app.viewTbl, app.comp());
            pax = app.Single_paxPattern; cla(pax);
            [PH, TH] = meshgrid(deg2rad(phU), thU);
            h = surface(pax, PH, TH, zeros(size(TH)), Z, 'FaceColor', 'interp', 'EdgeColor', 'none');   % R2025a: surfaces in polaraxes | v2.1: interp
            app.setTips(h, TH, rad2deg(PH), Z);   % v2.1: θ, φ, value
            pax.ThetaZeroLocation = 'top'; pax.ThetaDir = 'clockwise';
            rlim(pax, [0, max(thU)]);
            % v2.1: radial ticks every 30° labeled with °, gray, drawn over the surface (v2: hidden under it)
            % (as text that ignores the mouse: the axes' own labels, drawn on top, blocked hover DataTips at the centre and around them)
            set(pax, 'RTick', 0:30:180, 'RTickLabel', {}, 'Layer', 'top', 'RColor', '#666');
            text(pax, repmat(deg2rad(pax.RAxisLocation), 1, 7), 0:30:180, compose('%d°', 0:30:180), 'Color', [0.4 0.4 0.4], 'PickableParts', 'none', 'HitTest', 'off');
            lim = app.Range_Cir.Value;
            clim(pax, lim); app.colorBar(pax); colormap(pax, app.compMap());
            title(pax, [app.compLabel() '  |  radial axis: \theta, angular axis: \phi']);   % v2.1: display name
        end

        function drawSph(app)
            if isempty(app.viewTbl), return; end
            [thU, phU, Z] = app.gridComp(app.viewTbl, app.comp());
            ax = app.Single_Axes_3dSph; cla(ax); hold(ax, 'on');
            [PH, TH] = meshgrid(phU, thU);
            [X, Y, W] = deal(sind(TH) .* cosd(PH), sind(TH) .* sind(PH), cosd(TH));
            app.setTips(surf(ax, X, Y, W, Z, 'EdgeColor', 'none'), TH, PH, Z);   % v2.1: DataTips θ, φ, value
            lim = app.Range_3dSph.Value;
            clim(ax, lim); app.colorBar(ax); colormap(ax, app.compMap());
            app.overlayGrid(ax, 1.0001 * X, 1.0001 * Y, 1.0001 * W, Z, thU, phU);   % v2.1: Show Grid just outside the surface
            app.frame3D(ax); app.view3D(ax, [135 25], 1.35);   % v2.1: fixed cube around the origin: rotation about the pattern's centre
            app.drawXYZ(ax, 1.2);
            if app.Singel_CheckBox_overlayCut.Value, app.overlayCut3D(ax, 'sphere', lim); end
            app.Single_Label_3dSphTitle.Text = app.title3D();   % v2.1: title above the axes
            hold(ax, 'off');
        end

        function drawPol3(app)
            if isempty(app.viewTbl), return; end
            [thU, phU, Z] = app.gridComp(app.viewTbl, app.comp());
            ax = app.Single_Axes_3dPol; cla(ax); hold(ax, 'on');
            lim = app.Range_3dPol.Value;
            rho = max(Z - lim(1), 0) / max(lim(2) - lim(1), eps);
            [PH, TH] = meshgrid(phU, thU);
            [X, Y, W] = deal(rho .* sind(TH) .* cosd(PH), rho .* sind(TH) .* sind(PH), rho .* cosd(TH));
            app.setTips(surf(ax, X, Y, W, Z, 'EdgeColor', 'none'), TH, PH, Z);   % v2.1: DataTips θ, φ, value
            clim(ax, lim); app.colorBar(ax); colormap(ax, app.compMap());
            app.overlayGrid(ax, 1.0001 * X, 1.0001 * Y, 1.0001 * W, Z, thU, phU);   % v2.1: Show Grid just outside the surface
            app.frame3D(ax); app.view3D(ax, [135 25], 1.35);   % v2.1: fixed cube around the origin: rotation about the pattern's centre
            app.drawXYZ(ax, 1.2);
            if app.Singel_CheckBox_overlayCut.Value, app.overlayCut3D(ax, 'polar', lim); end
            app.Single_Label_3dPolTitle.Text = app.title3D();   % v2.1: title above the axes
            hold(ax, 'off');
        end

        function drawRect3(app)
            if isempty(app.viewTbl), return; end
            [thU, phU, Z] = app.gridComp(app.viewTbl, app.comp());
            ax = app.Single_Axes_3dRect; cla(ax);
            [phU, Z, xl] = app.phiSpan(phU, Z);   % v2.1: φ axis [0°, 360°] or [−180°, 180°] (switch)
            [PH, TH] = meshgrid(phU, thU);
            lim = app.Range_3dRect.Value;
            H = min(max(Z, lim(1)), lim(2));
            app.setTips(surf(ax, PH, TH, H, Z, 'EdgeColor', 'none'), TH, PH, Z);   % v2.1: height held within the color range; DataTips
            clim(ax, lim); app.colorBar(ax); colormap(ax, app.compMap());
            app.overlayGrid(ax, PH, TH, H + 0.002 * diff(lim), Z, thU, phU);   % v2.1: Show Grid on the surface
            xlim(ax, xl); ylim(ax, [0 180]); ax.YDir = 'reverse';
            ax.XTick = xl(1):60:xl(2); ax.YTick = 0:30:180;
            zlim(ax, lim); ax.PlotBoxAspectRatio = [2 1 0.7];   % v2.1: φ (360°) twice as long as θ (180°)
            xlabel(ax, '\phi (degree)'); ylabel(ax, '\theta (degree)'); zlabel(ax, 'dB');
            app.view3D(ax, [45 35]);   % v2.1: preset: φ (x) runs left to right in front, θ (y) away from the viewer
            title(ax, app.compLabel());   % v2.1: display name
        end

        function overlayGrid(app, ax, X, Y, Z, C, thU, phU)
            % v2.1: Show Grid on a 3-D pattern surface: its θ rows and φ columns at multiples of 30°, drawn just
            % above it (X, Y, Z already lifted), in the surface's own colors darkened (shadeGrids; no transparency, which would
            % turn anti-aliasing off). C: the surface's values, kept to recolor the lines when the color range changes.
            hold(ax, 'on');
            for style = ["row", "column"]
                G = X;
                if style == "row", G(mod(thU, 30) ~= 0, :) = NaN; else, G(:, mod(phU, 30) ~= 0) = NaN; end
                surface(ax, G, Y, Z, zeros([size(C), 3]), 'MeshStyle', style, 'FaceColor', 'none', 'EdgeColor', 'interp', ...
                    'UserData', C, 'Tag', 'APAT_Grid', 'Visible', app.Single_CheckBox_grid.Value, 'PickableParts', 'none');
            end
            app.shadeGrids(ax);
        end

        function shadeGrids(~, axs)
            % v2.1: colors of the Show Grid lines on AXS: 85 % of the color beneath (the axes' color map and limits)
            for ax = axs(:)'
                map = ax.Colormap; lim = ax.CLim; n = size(map, 1);
                for g = findobj(ax, 'Tag', 'APAT_Grid')'
                    k = min(max(floor((g.UserData - lim(1)) / diff(lim) * n) + 1, 1), n);
                    g.CData = 0.85 * reshape(map(k, :), [size(k), 3]);
                end
            end
        end

        function colorBar(app, ax)
            % v2.1: color bar labeled with the component and its unit, e.g. 'Total Gain [dB]'; on the 3-D plots
            % not pickable (a pickable bar takes the axes' DataTip and rotate gestures)
            cb = colorbar(ax);
            cb.Label.String = [app.compLabel() ' [dB]'];
            if isa(ax, 'matlab.ui.control.UIAxes') && ~isequal(ax, app.Single_Axes_Ctr), cb.PickableParts = 'none'; end
        end

        function setTips(app, h, TH, PH, Z)
            % v2.1: DataTips of a full-pattern surface: θ, φ (as shown) and the component's value
            app.setTipRows(h, [dataTipTextRow('Theta', TH, '%g°'); dataTipTextRow('Phi', PH, '%g°'); ...
                dataTipTextRow(app.compLabel(), Z, '%.2f dB')]);
        end

        function setTipRows(~, h, rows)
            % v2.1: custom DataTip rows in MATLAB's style (TeX: bold values; TeX characters in the labels escaped).
            % A primitive surface has no template before its first tip: one is made and removed; if even that fails, the plot
            % keeps MATLAB's default tips.
            for k = 1:numel(rows), rows(k).Label = regexprep(string(rows(k).Label), '([\\_^{}])', '\\$1'); end
            try
                h.DataTipTemplate.DataTipRows = rows;
            catch
                try
                    delete(datatip(h, 'DataIndex', 1)); h.DataTipTemplate.DataTipRows = rows;
                catch
                    return
                end
            end
            h.DataTipTemplate.Interpreter = 'tex';
        end

        function s = title3D(app)
            % v2.1: title of the 3D Spherical / Polar plots: the component and both angle spans
            s = sprintf('%s  |  θ: 0° to 180°, φ: 0° to 360°', strrep(app.compLabel(), '\_', '_'));
        end

        function frame3D(~, ax)
            % v2.1: 3D Spherical / Polar axes: a fixed cube ±1.25 around the origin, equal scales, hidden. v2's
            % axis('auto') fitted the box to the surface and the +X/+Y/+Z arrows (all on the positive side), so the camera turned
            % about a point off the pattern's centre.
            set(ax, 'XLim', [-1.25 1.25], 'YLim', [-1.25 1.25], 'ZLim', [-1.25 1.25], 'DataAspectRatio', [1 1 1], 'Visible', 'off', ...
                'PickableParts', 'all');   % hidden but hit-testable: hover, rotation, DataTips and the axes toolbar need it
        end

        function view3D(~, ax, azel, zoom)
            % v2.1: camera preset of a 3-D plot, [azimuth elevation] (3D Spherical / Polar: [135 25], zoomed 1.35 onto the
            % pattern; 3D Surface: [45 35]), set on the first draw only, so a redraw keeps the user's rotation. The zoom fixes the
            % view angle, so the pattern keeps its size while it turns (an automatic angle refits the box at every step).
            % Rotate + DataTip interactions set explicitly.
            if strcmp(ax.Tag, 'APAT_camera'), return; end
            [ax.CameraUpVectorMode, ax.CameraViewAngleMode] = deal('auto');
            view(ax, azel);
            if nargin > 3, camzoom(ax, zoom); end
            enableDefaultInteractivity(ax);   % after the camera calls: MATLAB's interactions and the axes toolbar
            ax.Interactions = [rotateInteraction, dataTipInteraction];
            ax.Tag = 'APAT_camera';
        end

        function drawXYZ(~, ax, L)
            % XYZ principal axes (X red, Y green, Z blue) with angle annotations.
            cols = {[0.85 0.10 0.10], [0.10 0.60 0.10], [0.10 0.20 0.90]};
            lbl = {'X (\phi=0)', 'Y (\phi=90)', 'Z (\theta=0)'}; d = eye(3);
            for k = 1:3
                quiver3(ax, 0, 0, 0, d(k, 1) * L, d(k, 2) * L, d(k, 3) * L, 0, 'Color', cols{k}, 'LineWidth', 1.6, 'MaxHeadSize', 0.25, 'PickableParts', 'none');
                text(ax, d(k, 1) * L * 1.12, d(k, 2) * L * 1.12, d(k, 3) * L * 1.12, lbl{k}, 'Color', cols{k}, 'FontWeight', 'bold', 'PickableParts', 'none');   % v2.1: not pickable
            end
            % text(ax, 0, 0, L * 1.30, '\theta=0', 'Color', cols{3}, 'FontSize', 8);
            % text(ax, L * 1.30, 0, 0, '\phi=0', 'Color', cols{1}, 'FontSize', 8);
            % text(ax, 0, L * 1.30, 0, '\phi=90', 'Color', cols{2}, 'FontSize', 8);
        end

        function overlayCut3D(app, ax, kind, lim)
            [~, C, ~, ~, geo] = app.cutData();
            v = C(:, 1);
            if kind == "sphere", r = ones(size(v));
            else, r = max(v - lim(1), 0) / max(lim(2) - lim(1), eps);
            end
            r = 1.001 * r;   % v2.1: flush on the surface (v2: 1.02 / 1.01 × the radius, 1.6 pt)
            plot3(ax, r .* sind(geo.th) .* cosd(geo.ph), r .* sind(geo.th) .* sind(geo.ph), r .* cosd(geo.th), '--k', 'LineWidth', 1.2, 'PickableParts', 'none');
        end

        %---- Cuts
        function cols = cutCols(app)
            if app.srcUD.isGainOnly
                cols = app.viewTbl.Properties.VariableNames(3);
            else
                all3 = {'E_Total_dB', 'E_RCP_dB', 'E_LCP_dB'};
                if app.Single_DropDown_cutField.Value == "Linear", all3(2:3) = {'E_TH_dB', 'E_PH_dB'}; end   % v2.1: Cut Fields
                sel = [app.CheckBox_Et.Value, app.CheckBox_Er.Value, app.CheckBox_El.Value];
                cols = all3(sel);
                if isempty(cols), cols = all3(1); end
            end
        end

        function [ang, C, names, ttl, geo] = cutData(app, type, val, cols)
            % Extract a cut as a full 0..360 circle: the active one (Cut type / Cut value / check boxes), or v2.1: TYPE ('Theta Cut'
            % / 'Phi Cut'), VAL and COLS given (the E- and H-plane HPBW of the Metadata)
            T = app.viewTbl;
            if nargin < 2, type = app.Single_DropDown_cutType.Value; val = app.Single_DropDown_cutValue.Value; cols = app.cutCols(); end
            if startsWith(type, 'Theta')   % phi sweep @ const theta
                thU = unique(T.Theta);
                [~, i] = min(abs(thU - val)); v = thU(i);
                A = sortrows(T(T.Theta == v, :), 'Phi');
                ang = A.Phi; C = A{:, cols};
                geo = struct('th', A.Theta, 'ph', A.Phi);
                ttl = sprintf('Theta Cut @ \\theta = %g°', v);
                if abs(v - 90) < 1e-9, ttl = [ttl ' (XY-plane)']; end
            else                                                        % theta sweep @ const phi (+ opposite half)
                phU = unique(mod(T.Phi, 360)); phU(phU == 360) = [];
                [~, i] = min(abs(phU - mod(val, 360))); v = phU(i);
                [~, j] = min(abs(phU - mod(v + 180, 360))); v2 = phU(j);
                A = sortrows(T(T.Phi == v, :), 'Theta');
                B = sortrows(T(T.Phi == v2, :), 'Theta', 'descend');
                if ~isempty(B) && B.Theta(1) == 180, B = B(2:end, :); end   % drop duplicate theta=180 (v2.1: only when present: a hemisphere lost a row)
                ang = [A.Theta; 360 - B.Theta];
                C = [A{:, cols}; B{:, cols}];
                geo = struct('th', [A.Theta; B.Theta], 'ph', [A.Phi; B.Phi]);
                ttl = sprintf('Phi Cut @ \\phi = %g°', v);
                planes = {'XZ', 'YZ'}; k = find(abs(mod(v, 180) - [0 90]) < 1e-9, 1);
                if ~isempty(k), ttl = sprintf('%s (%s-plane)', ttl, planes{k}); end
            end
            names = cellstr(app.texField(cols));   % v2.1: E_{Total}, E_{RHCP}, … in the legends
            ttl = [ttl ' [dB]'];   % v2.1: e.g. 'Phi Cut @ φ = 0° (XZ-plane) [dB]'
            if app.srcUD.isGainOnly, ttl = [app.compLabel(cols{1}) ' · ' ttl]; end   % a gain file: the column first
        end

        function s = texField(app, names)
            % v2.1: E-field component names as TeX labels: E_Total_dB → E_{Total}, E_RCP_dB → E_{RHCP}, …; a gain
            % file's column: its display name
            s = replace(erase(string(names), "_dB"), ["E_Total", "E_RCP", "E_LCP", "E_TH", "E_PH"], ...
                ["E_{Total}", "E_{RHCP}", "E_{LHCP}", "E_{Theta}", "E_{Phi}"]);
            if app.srcUD.isGainOnly, s = string(cellfun(@(c) app.compLabel(c), cellstr(names), 'UniformOutput', false)); end
        end

        function [type, val] = principalPlane(app, isE)
            % The E- or H-plane cut of the detected boresight axis (Cut type, Cut value)
            switch app.boresight
                case '+X', if isE, type = 'Phi Cut'; val = 0;   else, type = 'Theta Cut'; val = 90; end
                case '-X', if isE, type = 'Phi Cut'; val = 180; else, type = 'Theta Cut'; val = 90; end
                case '+Y', if isE, type = 'Phi Cut'; val = 90;  else, type = 'Theta Cut'; val = 90; end
                case '-Y', if isE, type = 'Phi Cut'; val = 270; else, type = 'Theta Cut'; val = 90; end
                otherwise, if isE, type = 'Phi Cut'; val = 0;   else, type = 'Phi Cut';   val = 90; end   % +Z / -Z
            end
        end

        function plotCut(app)
            if isempty(app.viewTbl), return; end
            [ang, C, names, ttl] = app.cutData();
            % v2.1: the ±180° switch also spans the cuts: angles past 180° read as negative (a great-circle cut: θ on the far
            % half as −θ; a conical cut: φ in [−180°, 180°]), sorted, the −180° end closing the line
            x0 = 0;
            if strcmp(app.Single_Switch_360_180.Value, '[-180° 180°]')
                x0 = -180;
                ang = mod(ang + 180, 360) - 180; ang(ang == -180) = 180;
                [ang, i] = sort(ang); C = C(i, :);
                if ang(end) == 180, ang = [-180; ang]; C = [C(end, :); C]; end
            end
            pax = app.Single_paxCut; ax = app.Single_AxesRect;
            cla(pax); cla(ax); hold(pax, 'on'); hold(ax, 'on');
            pax.ThetaLim = x0 + [0 360];
            n = size(C, 2); hP = gobjects(1, n); hR = gobjects(1, n);
            for k = 1:n
                hP(k) = polarplot(pax, deg2rad(ang), C(:, k), 'LineWidth', 1.4);
                hR(k) = plot(ax, ang, C(:, k), 'LineWidth', 1.4);
                rows = [dataTipTextRow('Angle', ang, '%g°'); dataTipTextRow('Magnitude', round(C(:, k), 2) + 0, '%.2f dB')];   % v2.1
                app.setTipRows(hP(k), rows); app.setTipRows(hR(k), rows);
            end
            % lim = sort([app.Range_Cut_Min.Value, app.Range_Cut_Max.Value]);
            lim = app.Range_Cut.Value;
            if lim(1) == lim(2), lim(2) = lim(1) + 1; end
            rlim(pax, lim); ylim(ax, lim); xlim(ax, x0 + [0 360]); ax.XTick = x0 + (0:30:360);
            xlabel(ax, 'Angle (degree)'); ylabel(ax, 'dB');

            % HPBW (wrap-aware, regions excluded from legends via explicit handles)
            app.Label_HPBW.Text = '';
            if app.Button_HPBW.Value
                [bw, lo, hi] = app.hpbw(ang, C(:, 1));
                if isfinite(bw)
                    lo = mod(lo - x0, 360) + x0; hi = lo + bw;   % v2.1: the bounds in the shown span
                    % v2.1: the −3 dB bounds under the beamwidth
                    app.Label_HPBW.Text = sprintf('HPBW\n%.1f°\n[%.1f°, %.1f°]', bw, lo, mod(hi - x0, 360) + x0);   % beamwidth, then its bounds
                    app.Label_HPBW.Tooltip = sprintf('−3 dB bounds: %.2f° to %.2f°', lo, mod(hi - x0, 360) + x0);
                    if hi > x0 + 360, segs = [lo, x0 + 360; x0, hi - 360];   % across the span's end
                    else,             segs = [lo, hi];
                    end
                    for s = 1:size(segs, 1)
                        thetaregion(pax, deg2rad(segs(s, 1)), deg2rad(segs(s, 2)), FaceColor=[0.85 0.33 0.10], FaceAlpha=0.12);
                        xregion(ax, segs(s, 1), segs(s, 2), FaceColor=[0.85 0.33 0.10], FaceAlpha=0.12);
                    end
                end
            end
            legend(pax, hP, names, 'Location', 'southoutside', 'Orientation', 'horizontal', 'Interpreter', 'tex');
            legend(ax, hR, names, 'Location', 'best', 'Interpreter', 'tex');
            title(ax, ttl); title(pax, ttl); ax.Visible = 'on';   % v2.1: the same title on both cut plots
            hold(pax, 'off'); hold(ax, 'off');
            app.applyGrid();   % v2.1: Show Grid
        end

        function [bw, lo, hi] = hpbw(~, ang, v)
            % Circular -3 dB beamwidth with linear interpolation across the wrap.
            bw = NaN; lo = NaN; hi = NaN;
            [a, ia] = unique(mod(ang(:), 360)); w = v(ia);
            if numel(a) < 4, return; end
            [pk, ip] = max(w);
            c = mod(a - a(ip) + 180, 360);                  % re-center peak at 180
            [c, is] = sort(c); ws = w(is);
            [~, iPk] = min(abs(c - 180));
            t = pk - 3;
            iL = find(ws(1:iPk) <= t, 1, 'last');
            iU = iPk - 1 + find(ws(iPk:end) <= t, 1, 'first');
            if isempty(iL) || isempty(iU), return; end
            cL = c(iL); if ws(iL + 1) ~= ws(iL), cL = interp1(ws([iL, iL + 1]), c([iL, iL + 1]), t); end
            cU = c(iU); if ws(iU - 1) ~= ws(iU), cU = interp1(ws([iU - 1, iU]), c([iU - 1, iU]), t); end
            lo = a(ip) + (cL - 180); hi = a(ip) + (cU - 180);
            bw = hi - lo;
        end

        %----  Coverage engine (3GPP-style CCDF over solid angle)
        function cov = ccdf(~, w, g, mask, thr)
            % Coverage(T)% = sum_in_region[ I(g > T) * dOmega ] / sum_in_region[ dOmega ] * 100
            % v2.1: w = each sample's solid angle (solidAngle), not sin(theta): exact on uneven grids, and the pole rows count
            w = w(mask);
            g = g(mask);
            cov = 100 * (w' * (g(:) > thr(:)')).' / max(sum(w), eps);
        end

        function w = solidAngle(~, th, ph)
            % v2.1: solid angle of each sample's cell on its even θ/φ grid (normalizePattern refuses any other):
            %   dOmega = (cos(θ − Δθ/2) − cos(θ + Δθ/2)) · Δφ        cell edges clamped to [0°, 180°] (the pole cells count)
            % (v2: sin θ · Δθ · Δφ, zero at the poles). The φ = 360° seam copy repeats φ = 0°: callers leave it out.
            t = unique(th); p = unique(ph);
            dt = t(2) - t(1); dp = p(2) - p(1);
            w = (cosd(max(th - dt / 2, 0)) - cosd(min(th + dt / 2, 180))) * deg2rad(dp);
        end

        function thr = covThresholds(app)
            thr = (app.Cov_Spinner_ThreshMin.Value : max(app.Cov_Spinner_Step.Value, 0.1) : app.Cov_Spinner_ThreshMax.Value)';
        end

        function covRunQuery(app, mode)
            % mode = "cov" : Coverage at Threshold  (given x=q -> solve y)
            % mode = "thr" : Threshold at Coverage  (given y=q -> solve x)
        
            ax = app.Cov_Axes;

            isCov = (mode == "cov");
        
            if isCov
                q = app.Cov_Spinner_queryCov.Value;      % threshold query value (x)
            else
                q = app.Cov_Spinner_queryThresh.Value;   % coverage query value (y)
            end
        
            sel = app.Cov_Tree.SelectedNodes;
            if isempty(sel), app.setStatus(app.Cov_StatusBar, 'Select a node to query.', true); return; end
        
            % Selected subtree ∩ checked (visible)
            jobs = app.collectRunNodes(sel, app.Cov_Tree.CheckedNodes);
            if isempty(jobs), app.setStatus(app.Cov_StatusBar, 'No checked results under selected node.', true); return; end
        
            % Legend hygiene
            if ~isempty(ax.Legend) && isvalid(ax.Legend)
                ax.Legend.Interpreter = 'none';
                ax.Legend.AutoUpdate  = 'off';
            end
        
            % --- formatting: "up to 2 decimals" (trim trailing zeros) ---
            fmtNum = @(v) regexprep(regexprep(sprintf('%.2f', v), '0+$', ''), '\.$', '');
            fmtDB  = @(v) sprintf('%s dB', fmtNum(v));
            fmtPct = @(v) sprintf('%s%%',  fmtNum(v));
        
            % DataTip rows with custom formatting (Threshold/Coverage)
            % Note: dataTipTextRow() requires returning strings/cells -> use arrayfun.
            dtRows = [ ...
                dataTipTextRow("Threshold", @(x,~) arrayfun(@(v) fmtDB(v),  x, 'UniformOutput', false)); ...
                dataTipTextRow("Coverage",  @(~,y) arrayfun(@(v) fmtPct(v), y, 'UniformOutput', false))];
        
            allJobs = app.covJobNodes();
            hit = false;
        
            for k = 1:numel(jobs)
                d = jobs(k).NodeData;
        
                idx = find(allJobs == jobs(k), 1, 'first');
                if isempty(idx) || ~isfield(d,'line') || ~isgraphics(d.line), continue; end
        
                % One tag per job per mode
                tag = sprintf('CovQ_%s_%d', mode, idx);
        
                % Replace only this job+mode's artifacts
                delete(findall(ax,     'Tag', tag));
                delete(findall(d.line, 'Tag', tag));
        
                % Ensure the line has the nicer datatip template
                try
                    d.line.DataTipTemplate.DataTipRows = dtRows;
                catch
                end
        
                % Compute the queried point (x,y)
                if isCov
                    [tu, iu] = unique(d.thr);
                    x = q;
                    y = interp1(tu, d.cov(iu), q, 'linear', NaN);
                else
                    [cu, iu] = unique(d.cov, 'last');
                    if numel(cu) < 2, continue; end
                    y = q;
                    x = interp1(cu, d.thr(iu), q, 'linear', 'extrap');
                end
                if ~isfinite(x) || ~isfinite(y), continue; end
        
                col = d.line.Color;
        
                % Draw projections + datatip (identical for both modes)
                % v2.1: dotted projections from the point to both axes, stopping at the curve, without labels
                xl = line(ax, [x x], [ax.YLim(1) y], 'Color', col, 'LineStyle', ':', 'HandleVisibility', 'off', 'PickableParts', 'none', 'Tag', tag);
        
                yl = line(ax, [-1000 x], [y y], 'Color', col, 'LineStyle', ':', 'HandleVisibility', 'off', 'PickableParts', 'none', 'Tag', tag);
        
                % v2.1: a marker at the exact queried point and its pinned tip (v2 pinned the tip on the curve, which
                % could snap it to the nearest computed threshold)
                mk = plot(ax, x, y, 'o', 'MarkerSize', 5, 'Color', col, 'MarkerFaceColor', col, 'HandleVisibility', 'off', 'Tag', tag);
                app.setTipRows(mk, [dataTipTextRow('Threshold', x, '%.2f dB'); dataTipTextRow('Coverage', y, '%.2f%%')]);
                dt = datatip(mk, 'DataIndex', 1, 'HandleVisibility', 'off', 'Tag', tag);
                dt.Location = 'northeast'; if x > mean(ax.XLim), dt.Location = 'northwest'; end   % opened inward
        
                % Optional: keep registry for other legacy code; never use it for deletion logic
                app.covMarks = app.covMarks(isvalid(app.covMarks));
                app.covMarks(end+1:end+2) = [xl yl];
        
                hit = true;
            end
        
            if hit
                if isCov, app.setStatus(app.Cov_StatusBar, sprintf('Coverage queried at %s.', fmtDB(q)), true);
                else,     app.setStatus(app.Cov_StatusBar, sprintf('Threshold queried at %s coverage.', fmtPct(q)), true);
                end
            else
                app.setStatus(app.Cov_StatusBar, 'Query value is outside selected checked range.', true);
            end
        end

        function s = axisLabel(~, th0, ph0)
            ph0 = mod(ph0, 360);
            key = [th0, ph0];
            names = {'+Z', [0 0]; '-Z', [180 0]; '+X', [90 0]; '-X', [90 180]; '+Y', [90 90]; '-Y', [90 270]};
            s = '';
            for k = 1:size(names, 1)
                if isequal(key, names{k, 2}), s = names{k, 1}; return; end
            end
            if th0 == 0, s = '+Z'; elseif th0 == 180, s = '-Z';
            else, s = sprintf('(θ %g,ϕ %g)', th0, ph0);
            end
        end

        function node = covPatternTarget(app)
            % Resolve the pattern node to compute on: selection (or its ancestor),
            % otherwise the most recently added pattern node.
            node = [];
            sel = app.Cov_Tree.SelectedNodes;
            if ~isempty(sel)
                n = sel(1);
                while ~isempty(n) && ~isempty(n.Parent)
                    if isstruct(n.NodeData) && strcmp(n.NodeData.kind, 'pattern') && ~isempty(n.NodeData.T), node = n; return; end   % v2.1: a results file (no pattern data) is not a target
                    if isa(n.Parent, 'matlab.ui.container.TreeNode'), n = n.Parent; else, break; end
                end
            end
            kids = app.Cov_TreeNode_Results.Children;
            for k = numel(kids):-1:1
                if isstruct(kids(k).NodeData) && strcmp(kids(k).NodeData.kind, 'pattern') && ~isempty(kids(k).NodeData.T)   % v2.1: the latest pattern with data (v2: a selected results file blocked Compute)
                    node = kids(k); return;
                end
            end
        end

        function node = covFindByPath(app, fp)
            node = [];
            kids = app.Cov_TreeNode_Results.Children;
            for k = 1:numel(kids)
                if isstruct(kids(k).NodeData) && isfield(kids(k).NodeData, 'path') && strcmp(kids(k).NodeData.path, fp)
                    node = kids(k); return;
                end
            end
        end

        function node = covAddPatternNode(app, name, T, fp)
            node = uitreenode(app.Cov_TreeNode_Results, 'Text', ['📡 ' name]);
            node.NodeData = struct('kind', 'pattern', 'T', T, 'name', name, 'path', fp, 'format', '');
            expand(app.Cov_Tree);
            app.Cov_Tree.CheckedNodes = [app.Cov_Tree.CheckedNodes; node];
            app.Cov_Tree.SelectedNodes = node;
            % component list & spike-free threshold bounds
            app.setComponentItems(app.Cov_DropDown_Component, T);   % v2.1: dB components only, display names
            g = T.(app.Cov_DropDown_Component.Value);
            b = app.covWindow(g); lo = b(1); hi = b(2);   % v2.1: 50-dB window under the peak
            app.Cov_Spinner_ThreshMax.Value = hi; app.Cov_Spinner_ThreshMin.Value = lo;
            if isempty(app.covJobNodes()), app.covShowRange([lo hi], false); end   % v2.1: the plot follows the thresholds until it has results
            set([app.Cov_Button_computeCov, app.Cov_Button_Reset, app.Cov_DropDown_Component, app.Cov_DropDown_ComponentLabel], 'Enable', 'on');
            app.setStatus(app.Cov_StatusBar, sprintf('Pattern "<b>%s</b>" added %s ready to compute coverage.', name, char(8212)), false);
        end

        function covAddJob(app, parentNode, thr, cov, tag, compName)
            app.covRunID = app.covRunID + 1;
            label = sprintf('📉 R%d %s %s%s%s', app.covRunID, tag, char(183), char(32), compName);
            h = plot(app.Cov_Axes, thr, cov, 'LineWidth', 1.6, 'DisplayName', label);
            app.setTipRows(h, [dataTipTextRow('Threshold', 'XData', '%.2f dB'); dataTipTextRow('Coverage', 'YData', '%.2f%%')]);   % v2.1
            ch = uitreenode(parentNode, 'Text', label);
            ch.NodeData = struct('kind', 'job', 'id', app.covRunID, 'tag', tag, 'thr', thr, 'cov', cov, 'line', h, 'label', label);
            expand(parentNode);
            app.Cov_Tree.CheckedNodes = [app.Cov_Tree.CheckedNodes; ch];
            legend(app.Cov_Axes, 'show', 'Location','southwest','Interpreter','none');
            set([app.Cov_Spinner_XMinLabel, app.ThreshLabel], 'Enable', 'on');
            set([app.Cov_Spinner_queryCov, app.Cov_Spinner_queryThresh, app.Cov_Button_queryCov, app.Cov_Button_queryThresh], 'Enable', 'on');
            set([app.Cov_Button_Export, app.Cov_Button_Clear, app.Cov_Button_queryCov, app.Cov_Button_queryThresh, app.Cov_Button_Reset], 'Enable', 'on');
        end

        function runNodes = collectRunNodes(app, rootNodes, filterNodes)
            % Collect job/run nodes under selected/highlighted tree node(s).
            %
            % Selection-only:      runNodes = app.collectRunNodes(app.Cov_Tree.SelectedNodes)
            % Selection ∩ checked: runNodes = app.collectRunNodes(app.Cov_Tree.SelectedNodes, app.Cov_Tree.CheckedNodes)

            allJobs = app.covJobNodes();      % all valid jobs
            runNodes = allJobs([]);           % typed empty

            if nargin < 2 || isempty(rootNodes) || isempty(allJobs)
                return
            end

            % 1) selected node(s) + all descendants
            subTreeNodes = findobj(rootNodes);

            % 2) keep only valid job nodes, preserve UI order
            runNodes = intersect(subTreeNodes, allJobs, 'stable');

            % 3) optional filter (e.g., CheckedNodes)
            if nargin >= 3 && ~isempty(filterNodes)
                runNodes = intersect(runNodes, filterNodes, 'stable');
            end
        end
        
        function jobs = covJobNodes(app)
            jobs = matlab.ui.container.TreeNode.empty;
            kids = app.Cov_TreeNode_Results.Children;
            for k = 1:numel(kids)
                sub = kids(k).Children;
                for j = 1:numel(sub)
                    if isstruct(sub(j).NodeData) && strcmp(sub(j).NodeData.kind, 'job')
                        jobs(end + 1) = sub(j);
                    end
                end
            end
        end

        function covRebuildTable(app)
            jobs = app.covJobNodes();
            checked = app.Cov_Tree.CheckedNodes;
            thr = app.covThresholds();
            T = table(thr, 'VariableNames', {'Threshold_dB'});
            names = {'Threshold (dB)'};
            for j = 1:numel(jobs)
                if ~ismember(jobs(j), checked), continue; end
                d = jobs(j).NodeData;
                [tu, iu] = unique(d.thr);
                T.(matlab.lang.makeValidName(sprintf('R%d_%s', d.id, d.tag))) = interp1(tu, d.cov(iu), thr, 'linear', NaN);
                names{end + 1} = sprintf('R%d %s %%', d.id, d.tag);  %#ok<AGROW>
            end
            app.Cov_Tabel.UserData = T;   % v2.1: the numbers, for Export Results
            app.Cov_Tabel.Data = array2table(compose('%.2f', T{:, :}), 'VariableNames', T.Properties.VariableNames);   % v2.1: always 2 decimals
            app.Cov_Tabel.ColumnName = names;
        end

        function covLoadResults(app, fp, T)
            % Coverage results file: column 1 = threshold, others = coverage curves.
            [~, nm] = fileparts(fp);
            node = uitreenode(app.Cov_TreeNode_Results, 'Text', ['📄 ' nm]);
            node.NodeData = struct('kind', 'pattern', 'T', table(), 'name', nm, 'path', fp);
            app.Cov_Tree.CheckedNodes = [app.Cov_Tree.CheckedNodes; node];
            thr = T{:, 1};
            for c = 2:width(T)
                app.covAddJob(node, thr, T{:, c}, 'Res', T.Properties.VariableNames{c});
            end
            expand(app.Cov_Tree);
            app.covRebuildTable();
            app.setStatus(app.Cov_StatusBar, sprintf('Coverage results file "%s" loaded (%d curves).', nm, width(T) - 1), false);
        end
   end
    

    % Callbacks that handle component events
    methods (Access = private)

        % Code that executes after component creation
        function startupFcn(app)
            % Cut's polaraxes
            app.Single_paxCut = polaraxes(app.Single_Grid_Polar);
            cla(app.Single_paxCut,"reset");
            reset(app.Single_paxCut);
            app.Single_paxCut.Layout.Row = [1 4];      app.Single_paxCut.Layout.Column = 3;
            app.Single_paxCut.ThetaZeroLocation='top';
            app.Single_paxCut.ThetaDir = 'clockwise';

            % Polar-Contour polaraxes
            app.Single_paxPattern = polaraxes(app.Single_gridCircular);
            cla(app.Single_paxPattern,"reset");
            reset(app.Single_paxPattern);
            app.Single_paxPattern.Layout.Row = [1 3]; app.Single_paxPattern.Layout.Column = 2;
            app.Single_paxPattern.ThetaZeroLocation='top';
            app.Single_paxPattern.ThetaDir = 'clockwise';

            % range-slider groups: {slider, minSpin, maxSpin, targets} | % targets is an N-by-2 cell array: {graphicsHandle, 'PropertyName'; ...}          
            % ---------------- Full pattern groups (decoupled from cut) ----------------
            app.FullRangeGroups = {
                app.Range_Ctr,    app.Range_Ctr_Min,     app.Range_Ctr_Max,     {app.Single_Axes_Ctr,    'CLim'}
                app.Range_Cir,    app.Range_Cir_Min,     app.Range_Cir_Max,     {app.Single_paxPattern,  'CLim'}
                app.Range_3dSph,  app.Range_3dSph_Min,   app.Range_3dSph_Max,   {app.Single_Axes_3dSph,  'CLim'}
                app.Range_3dPol,  app.Range_3dPol_Min,   app.Range_3dPol_Max,   {app.Single_Axes_3dPol,  'CLim'}
                app.Range_3dRect, app.Range_3dRect_Min,  app.Range_3dRect_Max,  {app.Single_Axes_3dRect, 'CLim'}};
            
            % ---------------- Cut groups (decoupled from full) ----------------
            app.CutRangeGroups = {app.Range_Cut, app.Range_Cut_Min, app.Range_Cut_Max, {app.Single_paxCut, 'RLim'; app.Single_AxesRect, 'YLim'}};
            
            % Optional: keep your original RangeGroups for compatibility
            app.RangeGroups = [app.FullRangeGroups; app.CutRangeGroups];
            
            % ---------------- Cache handles ONCE ----------------
            app.FullRangeSliders      = [app.FullRangeGroups{:,1}];
            app.FullMinRangeSpinners  = [app.FullRangeGroups{:,2}];   % doesn't include Single_Plot_Cmin
            app.FullMaxRangeSpinners  = [app.FullRangeGroups{:,3}];   % doesn't include Single_Plot_Cmax
            app.FullRangePlotTargets  = vertcat(app.FullRangeGroups{:,4});
            
            app.CutRangeSliders       = [app.CutRangeGroups{:,1}];
            app.CutMinRangeSpinners   = [app.CutRangeGroups{:,2}];
            app.CutMaxRangeSpinners   = [app.CutRangeGroups{:,3}];
            app.CutRangePlotTargets   = vertcat(app.CutRangeGroups{:,4});

            app.AllRangeSliders       = [app.FullRangeSliders, app.CutRangeSliders];
            set([app.AllRangeSliders, app.Cov_Spinner_XRange], 'MajorTicks', -250:10:100, 'MinorTicks', -250:100);   % v2.1: 10-dB labels (only those inside the limits show)
            
            % Separate selected-range state for cut plots
            app.cutLim = app.ctrLim;   % start same, then decouple
            
            % ---------------- Wire callbacks (explicit mode + scope) ----------------
            onFullSliderReleased = @(src,evt) app.onRangeUIChanged(src.Value, [], "full", true);
            onFullMinSpinner     = @(src,evt) app.onRangeUIChanged(src.Value,  1, "full", true);
            onFullMaxSpinner     = @(src,evt) app.onRangeUIChanged(src.Value,  2, "full", true);
            
            onCutSliderReleased  = @(src,evt) app.onRangeUIChanged(src.Value, [], "cut",  true);
            onCutMinSpinner      = @(src,evt) app.onRangeUIChanged(src.Value,  1, "cut",  true);
            onCutMaxSpinner      = @(src,evt) app.onRangeUIChanged(src.Value,  2, "cut",  true);
            
            set(app.FullRangeSliders,     'ValueChangedFcn', onFullSliderReleased);
            set(app.FullMinRangeSpinners, 'ValueChangedFcn', onFullMinSpinner);
            set(app.FullMaxRangeSpinners, 'ValueChangedFcn', onFullMaxSpinner);
            
            set(app.CutRangeSliders,      'ValueChangedFcn', onCutSliderReleased);
            set(app.CutMinRangeSpinners,  'ValueChangedFcn', onCutMinSpinner);
            set(app.CutMaxRangeSpinners,  'ValueChangedFcn', onCutMaxSpinner);
            
            % Global Plot Control spinners apply to BOTH domains (but are not rewritten by locals) [masters]
            % onGlobalMinSpinner   = @(src,evt) app.onRangeUIChanged(src.Value,  1, "all",  true);
            % onGlobalMaxSpinner   = @(src,evt) app.onRangeUIChanged(src.Value,  2, "all",  true);
            % set(app.Single_Plot_Cmin, 'ValueChangedFcn', onGlobalMinSpinner);
            % set(app.Single_Plot_Cmax, 'ValueChangedFcn', onGlobalMaxSpinner);
            % app.Single_Plot_Cmin.ValueChangedFcn = createCallbackFcn(app, @onRangeUIChanged, true);
            % app.Single_Plot_Cmax.ValueChangedFcn = createCallbackFcn(app, @onRangeUIChanged, true);
            % app.Single_Plot_Cmin.ValueChangedFcn = createCallbackFcn(app, @onGlobalRangeChanged, true);
            % app.Single_Plot_Cmax.ValueChangedFcn = createCallbackFcn(app, @onGlobalRangeChanged, true);
            onGlobalRangeChanged = @(s,e) app.onRangeUIChanged([app.Single_Plot_Cmin.Value, app.Single_Plot_Cmax.Value], 0, "all", true);
            set([app.Single_Plot_Cmin, app.Single_Plot_Cmax], 'ValueChangedFcn', onGlobalRangeChanged);
            
            % -------------------------------------------------------------------------

            % bulk callback set 
            set([app.CheckBox_Et, app.CheckBox_Er, app.CheckBox_El, app.Button_HPBW], 'ValueChangedFcn', createCallbackFcn(app, @onCutChanged, true));

            % v2.1: 2-D plots zoom and show DataTips, no pan (v2: the contour plot could be dragged off its grid)
            set([app.Single_Axes_Ctr, app.Single_AxesRect], 'Interactions', [zoomInteraction, dataTipInteraction]);
            % v2.1: Rw Sense applies at once; 'Same as Ra' resolves to the antenna's sense and shows it
            app.Single_DropDown_RxPol.ValueChangedFcn = @(~, ~) app.onRxSenseChanged();
            % v2.1: one camera for both sphere views: turning or zooming one turns the other
            app.cameraLink = linkprop([app.Single_Axes_3dSph, app.Single_Axes_3dPol], {'CameraPosition', 'CameraTarget', 'CameraUpVector', 'CameraViewAngle'});

            % Defaults
            % app.Cov_Axes.InteractionOptions.DatatipsPlacementMethod = "interpolate";
            % app.Single_AxesRect.InteractionOptions.DatatipsPlacementMethod = "interpolate";
            % app.Single_paxCut.InteractionOptions.DatatipsPlacementMethod = "interpolate";

            app.Single_Plot_Cmax.Value= 10;         app.Single_Plot_Cmin.Value=-40;     app.Single_Plot_Cstep.Value=5;
            app.Single_Spinner_Pt.Value= 0;         app.Single_Spinner_R.Value=1;       app.Single_Spinner_Rw.Value=6;
            app.Cov_Spinner_ThreshMin.Value=-40;    app.Cov_Spinner_ThreshMax.Value=10;
            app.Cov_Spinner_Step.Value=1;           app.Cov_Spinner_ConeAng.Value=45;
            app.Single_DropDown_cutValue.Limits = [0, 360];
            app.covMarks = gobjects(0);
            hold(app.Cov_Axes, 'on'); grid(app.Cov_Axes, 'on'); box(app.Cov_Axes, 'on'); ylim(app.Cov_Axes, [0, 100]);
            app.covResults = struct('label',{},'type',{},'thresholds',{},'coverage',{}, 'coneInfo',{},'gCol',{},'orientation',{});
            app.Single_tabData.Visible='off';       app.Single_DropDown_output.Visible='off';
            app.Single_DropDown_step.Visible='off'; app.Single_Panel_Rect.Visible='off';
            app.Single_Export_Output.Visible='off'; app.Single_Export_UAN.Visible='off';
            app.Single_Button_Coverage.Visible='off';
            app.FFDFreqDropDownLabel.Visible='off'; app.Single_DropDown_FFD.Visible='off';
            app.setStatus(app.Single_StatusBar, 'Ready -- load an antenna pattern file to begin 🚀', false);
            app.setStatus(app.Cov_StatusBar, 'Ready -- load an antenna pattern file to begin 🚀', false);
            % v2.1: a transient status message shows for 4 s, then the status line returns to its last persistent message
            app.statusTimer = timer('StartDelay', 4, 'ExecutionMode', 'singleShot', 'TimerFcn', @(~, ~) app.restoreStatus());

        end

        % Button pushed function: Single_Button_Load
        function onLoad(app, event)
            % File Reading
            fp = strtrim(app.Single_EditField_Path.Value);
            if isempty(fp) || ~isfile(fp) || strcmp(fp, app.filePath)
                % filters = {'*.uan;*.fz;*.out;*.cut;*.ffd;*.ffe;*.ffs', 'Antenna Pattern'; '*.csv;*.dat;*.txt', 'Gain / Coverage data'};
                filters = {'*.uan;*.fz;*.out;*.cut;*.ffd;*.ffe;*.ffs;*.csv;*.dat;*.txt;*.xlsx;*.xls;*.xlsm','Pattern/Gain Files'; '*.*', 'All files'};
                while true % same file re-selected → force re-browse
                    [f, p] = uigetfile(filters, 'Select an antenna pattern file');
                    if isequal(f, 0), return; end              % closed browser = cancel reading        % user cancelled
                    fp = fullfile(p, f);
                    if ~strcmp(fp, app.filePath), break; end   % different file → proceed
        
                    % same file re-selected → offer choice                    
                    choice = uiconfirm(app.UIFigure, sprintf('"<strong>%s</strong>" is already loaded', f), ... %choice = uiconfirm(app.UIFigure, sprintf('"%s" is already loaded.', f), ...
                        'File Already Loaded', 'Options', {'Select Another File', 'Cancel'}, ... % choice: 'Select Another File' → loop back to uigetfile
                        'DefaultOption', 1, 'CancelOption', 2, 'Interpreter', 'html');
                    if strcmp(choice, 'Cancel'), return; end   % cancel reading
                end
                app.Single_EditField_Path.Value = fp;
            end

            dlg = uiprogressdlg(app.UIFigure, 'Title','Loading Data', 'Message','Reading file… 📂', 'Indeterminate','on');
            cleaner = onCleanup(@() close(dlg)); % cleaner = onCleanup(@() delete(app.progressDlg));

            prev = {app.filePath, app.folderPath, app.baseName, app.fileName, app.rawTbl, app.ffdBlocks, app.freqs, app.srcUD, app.stdTbl};   % v2.1: restored on failure
            try
                out = app.readFile(fp);

                if out.userData.isCoverage      % redirect coverage results to the Coverage tab
                    delete(cleaner);
                    choice = uiconfirm(app.UIFigure, ...
                        'This looks like a coverage results file. Open it in the Coverage tab?', ...
                        'Coverage File Detected', 'Options', {'Open Coverage Tab', 'Cancel'}, ...
                        'DefaultOption', 1, 'CancelOption', 2);
                    if strcmp(choice, 'Open Coverage Tab')
                        app.TabGroup.SelectedTab = app.Tab2_Coverage;
                        app.Cov_EditField_filePath.Value = fp;
                        app.covLoadResults(fp, out.rawTbl);
                    end
                    return;
                end

                app.filePath = fp;
                [app.folderPath, app.baseName, ext] = fileparts(fp);
                app.fileName = [app.baseName, ext];
                app.rawTbl = out.rawTbl;
                app.ffdBlocks = out.blocks;
                app.freqs = out.freqs;
                app.srcUD = out.userData;
                app.Single_DropDown_RxPol.Value = 'Auto';   % v2.1: per file, the sense Auto resolves to is shown after processing

                dlg.Message = 'Processing… ';
                app.selectBlock(1);             % →  app.stdTbl
                app.refresh();
                app.Single_DropDown_cutField.Value = 'Circular';   % v2.1: Cut Fields from the detected polarization
                if startsWith(app.polLabel, 'Linear'), app.Single_DropDown_cutField.Value = 'Linear'; end
                app.onCutFieldChanged([]);

                % multi-frequency FFD selector (v2.1: set once the pattern is processed, so a failed load leaves the selectors as they were)
                if out.userData.isDep
                    items = arrayfun(@(k, f) ternary(isnan(f), sprintf('Pattern %d', k), sprintf('Pattern %d: %.4g GHz', k, f / 1e9)), 1:numel(out.blocks), out.freqs, 'UniformOutput', false);
                    app.Single_DropDown_FFD.Items = items;
                    app.Single_DropDown_FFD.Value = items{1};
                    set([app.Single_DropDown_FFD, app.FFDFreqDropDownLabel], 'Visible', 'on', 'Enable', 'on');
                else
                    set([app.Single_DropDown_FFD, app.FFDFreqDropDownLabel], 'Visible', 'off');
                end
                % v2.1: Format selector for a 6-column generic table (same place as the FFD selector; never both)
                isFmt = ~isempty(out.userData.format);
                if isFmt, app.Single_DropDown_Format.Value = out.userData.format; end
                set([app.Single_DropDown_Format, app.FormatDropDownLabel], 'Visible', isFmt, 'Enable', isFmt);

                % app.Single_StatusBar.Text = ['Pattern loaded: <b>' app.fileName '</b> | ' app.srcUD.source ' | ' num2str(height(app.viewTbl)) ' samples | boresight ' app.boresight];
                % v2.1: POB with 2 decimals; the gain-only line closes its <b>
                if strcmp (app.polLabel, 'n/a')
                    app.setStatus(app.Single_StatusBar, sprintf('Pattern loaded: <b>%s</b> | POB: <b>%.2f dBi</b>', app.fileName, app.POB), false);
                else
                    app.setStatus(app.Single_StatusBar, sprintf('Pattern loaded: <b>%s</b> | POB: <b>%.2f dBi</b> | Polarization: <b>%s</b>', app.fileName, app.POB, app.polLabel), false);
                end
                % app.Single_statusBar.Text=sprintf('<b>Loaded:</b> %s &nbsp;&nbsp; Peak=%.2f dBi &nbsp; Orient=%s', app.Single_fileName,app.POB,app.detectedOrientation);
            catch ME
                % v2.1: a failed load puts the previous pattern back (v2 kept the new path, so reloading the file was refused as
                % "already loaded", with the old pattern's plots under the new file's data)
                [app.filePath, app.folderPath, app.baseName, app.fileName, app.rawTbl, app.ffdBlocks, app.freqs, app.srcUD, app.stdTbl] = prev{:};
                if ~isempty(app.stdTbl), try, app.refresh(); catch, end, end %#ok<CTCH>
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Loading Error', 'Icon','error');
            end

            function r = ternary(c, a, b),  if c, r = a; else, r = b; end, end
            % ternary = @(c,a,b) c.*a + (~c).*b;
            % ternary = @(varargin) varargin{3 - (varargin{1} > 0)};
            % ternary = @(varargin) varargin{3 - logical(varargin{1})}; % ternary(c, a, b)
            % ternary = @(c,a,b) subsref({b,a}, substruct('{}', {logical(c)+1}));
            % ternary = @(c,a,b) subsref({b,a}, struct('type', '{}', 'subs', {{logical(c) + 1}}));
            % ternary_cell = @(c,a,b) cellfun(@(cc,aa,bb) (cc && aa) || (~cc && bb), c, a, b, 'UniformOutput', false);
        end

        % Button pushed function: Single_Button_Process
        function onProcess(app, event)
            if isempty(app.stdTbl), uialert(app.UIFigure, compose('No file! \nLoad an pattern first.'), 'Warning', 'Icon','warning'); return; end
            dlg = uiprogressdlg(app.UIFigure, 'Title', 'Processing', 'Message', 'Re-processing pattern...', 'Indeterminate', 'on');
            cleaner = onCleanup(@() close(dlg));
            try
                app.refresh();
                app.setStatus(app.Single_StatusBar, ['Re-processed <b>' app.fileName '</b> with current parameters ' char(9989)], true);
            catch ME
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Processing Error', 'Icon','error');
            end
        end

        % Button pushed function: Single_Export_Output
        function exportResults(app, event)
            if isempty(app.viewTbl), return; end
            [f, p, idx] = uiputfile({'*.csv', 'CSV (*.csv)'; '*.txt', 'Tab-delimited (*.txt)'; '*.xlsx', 'Excel (*.xlsx)'}, ...
                'Export Results', fullfile(app.folderPath, [app.baseName '_APAT_results.csv']));
            if isequal(f, 0), return; end
            try
                T = app.Single_Table_DataOut.Data;     % respect the active column filter
                if idx == 2, writetable(T, fullfile(p, f), 'Delimiter', '\t');
                else, writetable(T, fullfile(p, f));
                end
                app.setStatus(app.Single_StatusBar, ['Results exported to <b>' fullfile(p, f) '</b>'], true);
            catch ME
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Export Error', 'Icon','error');
            end
        end

        % Button pushed function: Single_Export_UAN
        function exportUAN(app, event)
            if isempty(app.uanTbl)
                uialert(app.UIFigure, 'No E-field data to export.', 'Export UAN'); return;
            end
            stepStr = num2str(min(diff(unique(app.uanTbl.Theta))));
            gMax = max([app.uanTbl.E_TH_DB; app.uanTbl.E_PH_DB]);   % v2.1: XGTD's maximum_gain, the stronger exported component's peak: the same in the header and the file name (v2: POB in the header)
            [f, p, idx] = uiputfile({'*.uan', 'XGTD user-defined antenna (*.uan)'; '*.csv', 'CSV (*.csv)'; '*.txt', 'Text (*.txt)'}, 'Export UAN / E-field data', ...
                fullfile(app.folderPath, [app.baseName '_' num2str(gMax, '%.5f') '_' stepStr 'deg.uan']));
            if isequal(f, 0), return; end
            dlg = uiprogressdlg(app.UIFigure, 'Title', 'Saving Data', 'Message', 'Writing file...', 'Indeterminate', 'on');
            cleaner = onCleanup(@() close(dlg));
            try
                fpOut = fullfile(p, f);
                switch idx
                    case 2, writetable(app.uanTbl, fpOut);
                    case 3, writetable(app.uanTbl, fpOut, 'Delimiter', '\t');
                    otherwise
                        U = app.uanTbl;
                        header = sprintf(['begin_<parameters>\nformat free\nphi_min %g\nphi_max %g\nphi_inc %g\n' ...
                            'theta_min %g\ntheta_max %g\ntheta_inc %g\ncomplex\nmag_phase\npattern gain\n' ...
                            'magnitude dB\nmaximum_gain %.5f\nphase degrees\ndirection degrees\n' ...
                            'polarization theta_phi\nend_<parameters>'], ...
                            min(U.Phi), max(U.Phi), min(diff(unique(U.Phi))), ...
                            min(U.Theta), max(U.Theta), min(diff(unique(U.Theta))), gMax);
                        writelines(header, fpOut);
                        writetable(U, fpOut, 'Delimiter', '\t', 'WriteVariableNames', false, 'WriteMode', 'append', 'FileType', 'text');
                end
                app.setStatus(app.Single_StatusBar, ['UAN exported to <b>' fpOut '</b>'], true);
            catch ME
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Export UAN Error', 'Icon','error');
            end
        end

        % Value changed function: Single_DropDown_output
        function filterOutput(app, event)

            % check-mark style multi-select column filter
            dd = app.Single_DropDown_output;
            if dd.Value > 0
                dd.UserData(dd.Value) = ~dd.UserData(dd.Value);
                dd.Value = 0;
            end
            dd.Items = regexprep(dd.Items, '^✓ ?', ''); % dd.Items = regexprep(dd.Items, ['^' char(10003) ' ?'], ''); % Remove check-marks if any
            on = find(dd.UserData) + 1;
            dd.Items(on) = append('✓ ', dd.Items(on)); % dd.Items(on) = append([char(10003) ' '], dd.Items(on));
            removeStyle(dd);   % v2.1: v2 stacked two new styles on every click
            addStyle(dd, uistyle('FontWeight', 'bold', 'FontColor', 'black', 'BackgroundColor', [0.8 1 0.8]), 'Item', find([false, dd.UserData]));
            addStyle(dd, uistyle('FontColor', [0.5 0.5 0.5], 'BackgroundColor', [0.9 0.9 0.9]), 'Item', find([true, ~dd.UserData]));
            keep = [true, true, dd.UserData];
            app.Single_Table_DataOut.Data = app.viewTbl(:, keep);
            app.Single_Table_DataOut.ColumnName = app.ColumnAll(keep);
            app.showPowerControls();   % v2.1                   
        end

        function showPowerControls(app)
            % v2.1: Tx power shown only while a column using it (EIRP_dBW, PFD_Wm2, E_field_Vm) is shown in Results;
            % distance only with PFD_Wm2 or E_field_Vm (column filter); both hidden by default
            dd = app.Single_DropDown_output; shown = {};
            if ~isempty(dd.UserData) && ~isempty(app.ColumnNames), shown = app.ColumnNames(logical(dd.UserData)); end
            set([app.Single_Spinner_Pt, app.Single_DropDown_Pt, app.TransmitPowerLabel], 'Visible', any(ismember({'EIRP_dBW', 'PFD_Wm2', 'E_field_Vm'}, shown)));
            set([app.Single_Spinner_R, app.Single_DropDown_R, app.DistanceLabel], 'Visible', any(ismember({'PFD_Wm2', 'E_field_Vm'}, shown)));
        end

        % Value changed function: Single_DropDown_step
        function stepChanged(app, event)
            app.applyStep();
            app.updateTables();
            app.plotPattern();
            app.plotCut();
        end

        % Button down function: Single_tabDataOut
        function Single_tabDataOutButtonDown(app, event)
            % Show the Columns' Filter only when the Results Table/Tab is in view
            app.Single_DropDown_output.Visible = 'on';
        end

        % Button pushed function: Single_Button_Coverage
        function Single_Button_CoveragePushed(app, event)
            app.TabGroup.SelectedTab = app.Tab2_Coverage;
            app.Cov_EditField_filePath.Value = app.filePath;
            if isempty(app.covFindByPath(app.filePath))
                app.covAddPatternNode(app.baseName, app.viewTbl, app.filePath);
            end
        end

        % Button pushed function: Cov_Button_Load
        function Cov_Button_LoadPushed(app, event)
            fp = strtrim(app.Cov_EditField_filePath.Value);
            if isempty(fp) || ~isfile(fp) || ~isempty(app.covFindByPath(fp))
                filters = {'*.uan;*.fz;*.out;*.ffd;*.ffe;*.ffs;*.cut;*.csv;*.dat;*.txt;*.xlsx;*.xls;*.xlsm', 'Pattern / coverage data'; '*.*', 'All files'};
                [f, p] = uigetfile(filters, 'Select a pattern or coverage results file');
                if isequal(f, 0), return; end
                fp = fullfile(p, f);
            end
            existing = app.covFindByPath(fp);
            if ~isempty(existing)
                app.Cov_Tree.SelectedNodes = existing;
                app.setStatus(app.Cov_StatusBar, 'File already loaded -- node selected. Add another job or load a different file.', true);
                return;
            end
            app.Cov_EditField_filePath.Value = fp;
            try
                out = app.readFile(fp);
                if out.userData.isCoverage
                    app.covLoadResults(fp, out.rawTbl);
                else
                    stdT = app.normalizePattern(out.blocks{1});   % multi-freq FFD: block 1
                    stdT.Properties.UserData = out.userData;
                    patT = app.processPattern(stdT, app.getParam());
                    [~, nm] = fileparts(fp);
                    node = app.covAddPatternNode(nm, patT, fp);
                    node.NodeData.format = out.userData.format;   % v2.1: a 6-column generic table's Format ('' otherwise)
                    app.covSetOrientation(patT);
                end
                app.covSyncFormat();   % v2.1: Format selector for the pattern node in use
                app.Cov_Panel_Results.Visible = 'on';
            catch ME
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Coverage Load Error', 'Icon','error');
            end
        end

        function covSetOrientation(app, patT)
            % Coverage cone axis from the pattern's boresight. v2.1: the main tab's boresight is kept (v2's detectOrientation
            % overwrote it, so the main E/H-plane cuts followed the Coverage tab's pattern)
            main = app.boresight;
            app.detectOrientation(patT);
            app.Cov_DropDown_Orientation.Value = app.boresight;
            app.boresight = main;
            app.Cov_DropDown_OrientationValueChanged();
        end

        function covSyncFormat(app)
            % v2.1: the Coverage tab's Format selector, shown for a pattern node read from a 6-column generic table
            node = app.covPatternTarget();
            on = ~isempty(node) && isfield(node.NodeData, 'format') && ~isempty(node.NodeData.format);
            if on, app.Cov_DropDown_Format.Value = node.NodeData.format; end
            set([app.Cov_DropDown_Format, app.Cov_DropDown_FormatLabel], 'Visible', on, 'Enable', on);
        end

        % Value changed function: Cov_DropDown_Format
        function onCovFormatChanged(app, event)
            % v2.1: the pattern node's 6-column table re-read with the chosen Format; its jobs so far keep their results
            node = app.covPatternTarget();
            if isempty(node), return; end
            try
                out = app.readFile(node.NodeData.path, app.Cov_DropDown_Format.Value);
                stdT = app.normalizePattern(out.blocks{1}); stdT.Properties.UserData = out.userData;
                patT = app.processPattern(stdT, app.getParam());
                node.NodeData.T = patT; node.NodeData.format = out.userData.format;
                app.setComponentItems(app.Cov_DropDown_Component, patT);
                app.Cov_DropDown_ComponentValueChanged();   % threshold bounds of the new values
                app.covSetOrientation(patT);
                app.setStatus(app.Cov_StatusBar, sprintf('Pattern <b>"%s"</b> re-read as <b>%s</b>.', node.NodeData.name, ...
                    app.Cov_DropDown_Format.Items{strcmp(app.Cov_DropDown_Format.ItemsData, out.userData.format)}), true);
            catch ME
                app.Cov_DropDown_Format.Value = node.NodeData.format;
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Format Error', 'Icon', 'error');
            end
        end

        function b = covWindow(~, g)
            % v2.1: coverage thresholds preset: a 50-dB window under the peak rounded up to 5 dB
            b = ceil(max(g) / 5) * 5 + [-50 0];
        end

        function covShowRange(app, b, widen)
            % v2.1: the coverage plot's threshold axis (slider, Min/Max spinners, XLim) set to B, or widened to cover it
            if widen, b = [min(b(1), app.Cov_Axes.XLim(1)), max(b(2), app.Cov_Axes.XLim(2))]; end
            set([app.Cov_Spinner_XMin, app.Cov_Spinner_XMax], 'Limits', [-250 100]);
            [app.Cov_Spinner_XMin.Value, app.Cov_Spinner_XMax.Value] = deal(b(1), b(2));
            app.Cov_Spinner_XMin.Limits = [-250, b(2) - 1]; app.Cov_Spinner_XMax.Limits = [b(1) + 1, 100];
            app.Cov_Spinner_XRange.Limits = [min(app.Cov_Spinner_XRange.Limits(1), b(1)), max(app.Cov_Spinner_XRange.Limits(2), b(2))];
            app.Cov_Spinner_XRange.Value = b;
            app.Cov_Axes.XLim = b;
        end

        % Button pushed function: Cov_Button_computeCov
        function Cov_Button_computeCovPushed(app, event)
            node = app.covPatternTarget();
            if isempty(node) || isempty(node.NodeData.T)
                uialert(app.UIFigure, 'Load (or select) an antenna pattern node first.', 'Compute Coverage');
                return;
            end
            try
                T = node.NodeData.T;
                compName = app.Cov_DropDown_Component.Value;
                thr = app.covThresholds();
                if app.Cov_ButtonGroup_Btn_Conical.Value
                    th0 = app.Cov_Spinner_ConeTH.Value; ph0 = app.Cov_Spinner_ConePH.Value;
                    a = app.Cov_Spinner_ConeAng.Value;
                    % spherical law of cosines: angular distance to the cone axis
                    d = acosd(min(max(cosd(T.Theta) .* cosd(th0) + sind(T.Theta) .* sind(th0) .* cosd(T.Phi - ph0), -1), 1));
                    mask = d <= a;
                    tag = sprintf('Con_%s_%g°', app.axisLabel(th0, ph0), a);
                    tagFull = sprintf('Conical coverage %s α=%g°', app.axisLabel(th0, ph0), a);
                else
                    mask = true(height(T), 1);
                    tag = 'Sph';
                    tagFull = 'Spherical coverage';
                end
                mask = mask & T.Phi < 360;   % v2.1: the φ = 360° seam copy repeats φ = 0°: counted once
                cov = app.ccdf(app.solidAngle(T.Theta, T.Phi), T.(compName), mask, thr);
                app.covAddJob(node, thr, cov, tag, compName);
                app.covShowRange([thr(1) thr(end)], true);   % v2.1: the plot widens to cover the results
                app.covRebuildTable();
                app.Cov_Panel_Results.Visible = 'on';
                app.setStatus(app.Cov_StatusBar, sprintf('Run-<b>%d</b> computed: <b>%s</b> on <b>"%s"</b> (%s, %d thresholds).', app.covRunID, tagFull, node.NodeData.name, compName, numel(thr)), true);
            catch ME
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Coverage Error', 'Icon','error');
            end
        end

        % Button pushed function: Cov_Button_Reset
        function Cov_Button_ResetPushed(app, event)
            delete(app.Cov_TreeNode_Results.Children);        % Remove result tree nodes
            delete(allchild(app.Cov_Axes));                   % Hard-clear axes contents % delete(findall(app.Cov_Axes, '-regexp', 'Tag', '^CovQ_'));
            cla(app.Cov_Axes); legend(app.Cov_Axes, 'off');   % Clear Axes & Legend
            hold(app.Cov_Axes, 'on'); grid(app.Cov_Axes, 'on'); box(app.Cov_Axes, 'on'); ylim(app.Cov_Axes, [0, 100]);     % Reinitialize axes look
            app.Cov_Tabel.Data = []; app.Cov_Tabel.UserData = []; app.Cov_Tabel.ColumnName = {'Threshold (dB)'; 'Coverage %'}; % Reset table
            app.covRunID = 0;                                 % Reset internal state
            % delete(app.covMarks(isgraphics(app.covMarks))); % Delete tracked marks
            app.covMarks = gobjects(0);                       % Reset the registry
            set([app.Cov_Button_computeCov, app.Cov_Button_Export, app.Cov_Button_Clear, app.Cov_Button_queryCov, app.Cov_Button_queryThresh, app.Cov_Button_Reset], 'Enable', 'off');
            % Reset X-range controls
            set([app.Cov_Button_computeCov, app.Cov_Button_Export, app.Cov_Button_Clear, app.Cov_Button_queryCov, app.Cov_Button_queryThresh, app.Cov_Button_Reset], 'Enable', 'off');
            [app.Cov_Spinner_XRange.Limits, app.Cov_Spinner_XRange.Value, app.covXLim] = deal([-40, 10]);
            set([app.Cov_Spinner_XMin, app.Cov_Spinner_XMax], 'Limits', [-250 100]);   % v2.1: the spinners' crossover limits too
            [app.Cov_Spinner_ThreshMin.Value, app.Cov_Spinner_XMin.Value] = deal(-40);
            [app.Cov_Spinner_ThreshMax.Value, app.Cov_Spinner_XMax.Value] = deal(10);
            app.Cov_Axes.XLim = [-40, 10];   % v2.1: the plot's X range back too (v2 left it as it was)
            
            app.setStatus(app.Cov_StatusBar, 'Coverage workspace reset 🔄', true);
        end

        % Button pushed function: Cov_Button_Clear
        function Cov_Button_ClearPushed(app, event)
            % Clear Coverage DataTips/query markers for selected node/subtree only: Node-aware datatip cleaning (selected subtree, or everything)
            ax  = app.Cov_Axes;
            sel = app.Cov_Tree.SelectedNodes;
            if isempty(sel)
                app.setStatus(app.Cov_StatusBar, 'Select a node to clear.', true);
                return
            end
        
            % Clear selected subtree (leaf-only or parent->children). Ignore checked state here
            % so you can clear hidden artifacts too, if any exist.
            targets = app.collectRunNodes(sel);
            if isempty(targets)
                app.setStatus(app.Cov_StatusBar, 'No coverage results under selected node.', true);
                return
            end
        
            allJobs = app.covJobNodes();
        
            for k = 1:numel(targets)
                d = targets(k).NodeData;
        
                idx = find(allJobs == targets(k), 1, 'first');
                if isempty(idx) || ~isfield(d,'line') || ~isgraphics(d.line), continue; end
        
                tagCov = sprintf('CovQ_cov_%d', idx);
                tagThr = sprintf('CovQ_thr_%d', idx);
        
                % Delete ONLY this job's tagged query markers (axes-level)
                delete(findall(ax, 'Tag', tagCov));
                delete(findall(ax, 'Tag', tagThr));
        
                % Delete ONLY this job's tagged datatips (line-level)
                delete(findall(d.line, 'Tag', tagCov));
                delete(findall(d.line, 'Tag', tagThr));
        
                % Optional: remove any legacy/untagged datatips on this line only
                delete(findall(d.line, 'Type', 'datatip'));
            end
        
            % IMPORTANT: do not delete all covMarks here; just prune dead handles
            app.covMarks = app.covMarks(isvalid(app.covMarks));
        
            app.setStatus(app.Cov_StatusBar, 'Selected DataTips and query markers cleared.', true);
        end

        % Button pushed function: Cov_Button_Export
        function Cov_Button_ExportPushed(app, event)
            % export all Coverage's Jobs/Run Table
            if isempty(app.Cov_Tabel.Data), return; end
            [f, p] = uiputfile({'*.csv'; '*.txt'; '*.xlsx'}, 'Export Coverage Results', fullfile(app.folderPath, 'coverage_results.csv'));
            if isequal(f, 0), return; end
            try
                writetable(app.Cov_Tabel.UserData, fullfile(p, f));   % v2.1: the numbers, not the 2-decimal texts shown
                app.setStatus(app.Cov_StatusBar, ['Coverage results exported to ' fullfile(p, f)], true);
            catch ME
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Export Error', 'Icon','error');
            end
        end

        % Button pushed function: Cov_Button_toMain
        function Cov_Button_toMainPushed(app, event)
            app.TabGroup.SelectedTab = app.Tab1_Single;
        end

        % Selection changed function: Cov_ButtonGroup_CovType
        function Cov_ButtonGroup_CovTypeSelectionChanged(app, event)
            on = app.Cov_ButtonGroup_Btn_Conical.Value;
            set([app.Cov_Spinner_ConeTH, app.Cov_Spinner_ConePH, app.Cov_Spinner_ConeAng, app.ConeSpinnerLabel, ...
                app.ConeLabel, app.ConeAngleLabel, app.Cov_DropDown_Orientation, app.Cov_DropDown_OrientationLabel], 'Enable', on);
        end

        % Value changed function: Cov_DropDown_Orientation
        function Cov_DropDown_OrientationValueChanged(app, event)
            % map = containers.Map({'+Z', '-Z', '+X', '-X', '+Y', '-Y'}, {[0 0], [180 0], [90 0], [90 180], [90 90], [90 270]});
            map = {'+X', 90, 0; '-X', 90, 180; '+Y', 90, 90; '-Y', 90, 270; '+Z', 0, 0; '-Z', 180, 0};
            k = find(strcmp(map(:, 1), app.Cov_DropDown_Orientation.Value), 1);
            if ~isempty(k)
                app.Cov_Spinner_ConeTH.Value = map{k, 2};
                app.Cov_Spinner_ConePH.Value = map{k, 3};
            end
            
        end

        % Value changed function: Cov_DropDown_Component
        function Cov_DropDown_ComponentValueChanged(app, event)
            node = app.covPatternTarget();
            if isempty(node) || isempty(node.NodeData.T), return; end
            g = node.NodeData.T.(app.Cov_DropDown_Component.Value);
            b = app.covWindow(g); lo = b(1); hi = b(2);   % v2.1: 50-dB window under the peak
            app.Cov_Spinner_ThreshMax.Value = hi; app.Cov_Spinner_ThreshMin.Value = lo;            
        end

        % Button pushed function: Cov_Button_queryCov
        function Cov_Button_queryCovPushed(app, event)
            % Query Coverage at Specific Threshold: Coverage at a given threshold, with datatips + dotted projections
            app.covRunQuery("cov");
        end

        % Button pushed function: Cov_Button_queryThresh
        function Cov_Button_queryThreshPushed(app, event)
            % Query Threshold at Specific Coverage (Inverse CCDF): threshold at a given coverage percentage, with datatips + dotted projections
            app.covRunQuery("thr");
        end

        % Callback function: Cov_Tree
        function Cov_TreeCheckedNodesChanged(app, event)
            % tree_CheckChange/node_CheckChange (nodes = event.LeafCheckedNodes;)
            % checkbox click state changes (check/uncheck) handling
            % tree_CheckChange/node_CheckChange (nodes = event.LeafCheckedNodes;)
            % checkbox click state changes (check/uncheck) handling
            checked = app.Cov_Tree.CheckedNodes;
            jobs    = app.covJobNodes();
            ax      = app.Cov_Axes;
        
            for j = 1:numel(jobs)
                d = jobs(j).NodeData;
                vis = matlab.lang.OnOffSwitchState(ismember(jobs(j), checked));
        
                d.line.Visible = vis;
        
                % Hide/show all query artifacts owned by this job (both query types)
                tagCov = sprintf('CovQ_cov_%d', j);
                tagThr = sprintf('CovQ_thr_%d', j);
        
                set(findall(ax,     'Tag', tagCov), 'Visible', vis);
                set(findall(d.line, 'Tag', tagCov), 'Visible', vis);
        
                set(findall(ax,     'Tag', tagThr), 'Visible', vis);
                set(findall(d.line, 'Tag', tagThr), 'Visible', vis);
        
                % (Optional) legacy: datatips directly on line (if you still have older ones)
                set(findall(d.line, 'Type', 'datatip'), 'Visible', vis);
            end
        
            app.covRebuildTable();
            
        end

        % Selection changed function: Cov_Tree
        function Cov_TreeSelectionChanged(app, event)
            % tree_SelectChange/node_SelectChange (node = event.SelectedNodes; | data = [nodes.NodeData])
            % Handling tree nodes highlighting logic → dynamically update the StatusBar to show the summary of the highlighted node
            sel = app.Cov_Tree.SelectedNodes;
            app.covSyncFormat();   % v2.1: Format selector of the node in use
            jobs = app.covJobNodes();   % v2.1: the selected curve, or a selected file's curves, drawn 1 pt thicker
            for k = 1:numel(jobs)
                set(jobs(k).NodeData.line, 'LineWidth', 1.6 + (~isempty(sel) && (isequal(jobs(k), sel(1)) || isequal(jobs(k).Parent, sel(1)))));
            end
            if isempty(sel) || ~isstruct(sel(1).NodeData), app.setStatus(app.Cov_StatusBar, 'Ready.', true); return; end
            d = sel(1).NodeData;
            if strcmp(d.kind, 'job')
                [~, i] = min(abs(d.cov - 50));
                app.setStatus(app.Cov_StatusBar, sprintf('%s | <b>50%%</b>-coverage threshold %s <b>%.2f dB</b> | max <b>%.1f%%</b> @ <b>%.1f dB</b>', ...
                    d.label, char(8776), d.thr(i), max(d.cov), d.thr(find(d.cov == max(d.cov), 1, 'last'))), true);
            else
                if isscalar(sel(1).Children)
                    app.setStatus(app.Cov_StatusBar, sprintf('Pattern <b>"%s"</b> -- <b>%d</b> coverage job.', d.name, numel(sel(1).Children)), true);
                else
                    app.setStatus(app.Cov_StatusBar, sprintf('Pattern <b>"%s"</b> -- <b>%d</b> coverage jobs.', d.name, numel(sel(1).Children)), true);
                end
            end
        end

        % Value changed function: Single_DropDown_cutType
        function Single_DropDown_cutTypeValueChanged(app, event)
            isTheta = startsWith(app.Single_DropDown_cutType.Value, 'Theta');
            app.Single_DropDown_cutValue.Limits = [0, 180 + 180 * ~isTheta];
            app.onCutChanged();
        end

        % Value changed function: Single_Switch_EHplane
        function Single_Switch_EHplaneValueChanged(app, event)
            % Principal-plane cuts derived from the detected boresight axis.
            [type, val] = app.principalPlane(startsWith(app.Single_Switch_EHplane.Value, 'E'));
            app.Single_DropDown_cutType.Value = type;
            app.Single_DropDown_cutValue.Value = val;
            app.onCutChanged();
        end

        % Value changed function: Single_DropDown_FFD
        function onFFDChanged(app, event)
            k = find(strcmp(app.Single_DropDown_FFD.Items, app.Single_DropDown_FFD.Value), 1);
            app.selectBlock(k);
            app.refresh();
            app.setStatus(app.Single_StatusBar, sprintf('Switched to FFD block %d (%s).', k, app.Single_DropDown_FFD.Value), true);
        end

        % Value changed function: Single_DropDown_Component
        function onComponentChanged(app, event)
            app.initRanges();
            app.plotPattern();
        end

        % Value changed function: Single_DropDown_cutValue
        function onCutChanged(app, event)
            app.plotCut();
            if app.Singel_CheckBox_overlayCut.Value, app.drawSph(); app.drawPol3(); end            
        end

        function onCutFieldChanged(app, event)
            % v2.1: Cut Fields: the cut's polarized pair, circular (E_RHCP, E_LHCP) or linear (E_Theta, E_Phi)
            pair = ["E_{RHCP}", "E_{LHCP}"]; if app.Single_DropDown_cutField.Value == "Linear", pair = ["E_{Theta}", "E_{Phi}"]; end
            l = findobj(app.Single_gridEcut, 'Type', 'uilabel'); [~, i] = sort(arrayfun(@(x) x.Layout.Row, l));   % the rows 2 and 3 labels
            set(l(i(2:3)), {'Text'}, cellstr("\fontname{Helvetica}" + pair)');
            if ~isempty(app.viewTbl), app.onCutChanged(event); end
        end

        % Value changed function: Singel_CheckBox_overlayCut
        function onOverlayChanged(app, event)
            app.drawSph(); app.drawPol3();
        end

        % Button pushed function: Button_ExportCut
        function exportCut(app, event)
            if isempty(app.viewTbl), return; end
            [ang, C, ~, ttl] = app.cutData();
            ttl = replace(ttl, {'\theta', '\phi'}, {'θ', 'φ'});   % TeX symbols as text
            cols = app.cutCols();
            T = array2table([ang, C], 'VariableNames', [{'Angle_deg'}, cols]);
            [f, p] = uiputfile({'*.csv'; '*.txt'}, 'Export Cut', fullfile(app.folderPath, [app.baseName '_cut.csv']));
            if isequal(f, 0), return; end
            try
                writetable(T, fullfile(p, f));
                app.setStatus(app.Single_StatusBar, ['Cut (' ttl ') exported to <b>' fullfile(p, f) '</b>'], true);
            catch ME
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Export Cut Error', 'Icon','error');
            end
        end

        % Value changed function: Single_Plot_Cstep
        function drawContour(app, event)
            if isempty(app.viewTbl), return; end
            [thU, phU, Z] = app.gridComp(app.viewTbl, app.comp());
            ax = app.Single_Axes_Ctr; cla(ax);
            lim = app.Range_Ctr.Value;   % v2.1: the Colorbar step sets the colorbar ticks (applyTicks), not the colors
            % contourf(ax, phU, thU, Z, lim(1):stp:lim(2), 'LineColor', 'none'); shading(ax, 'interp'); 
            % surf(ax, phU, thU, Z, 'EdgeColor','none'); view(2)
            % imagesc(ax, phU, thU, Z);
            [phU, Z, xl] = app.phiSpan(phU, Z);   % v2.1: φ axis [0°, 360°] or [−180°, 180°] (switch)
            h = pcolor(ax, phU, thU, Z, FaceColor='interp', LineStyle='none');
            [PH, TH] = meshgrid(phU, thU); app.setTips(h, TH, PH, Z);   % v2.1: DataTips θ, φ, value
            clim(ax, lim); app.colorBar(ax); colormap(ax, app.compMap());
            xlim(ax, xl); ylim(ax, [0 180]); ax.YDir = 'reverse';
            ax.XTick = xl(1):30:xl(2); ax.YTick = 0:15:180;
            xlabel(ax, '\phi (degree)'); ylabel(ax, '\theta (degree)');
            title(ax, app.compLabel());   % v2.1: display name
        end

        function [ph, Z, xl] = phiSpan(app, ph, Z)
            % v2.1: φ axis of the rectangular plots: [0°, 360°] as stored, or [−180°, 180°] when the switch says so
            xl = [0 360];
            if ~strcmp(app.Single_Switch_360_180.Value, '[-180° 180°]'), return; end
            xl = [-180 180];
            keep = ph < 360; ph = ph(keep); Z = Z(:, keep);         % without the 360° seam copy
            ph(ph > 180) = ph(ph > 180) - 360;
            [ph, i] = sort(ph); Z = Z(:, i);
            if ph(end) == 180, ph = [-180; ph]; Z = [Z(:, end), Z]; end   % the seam at −180°
        end

        % Callback function: Cov_Spinner_XRange, Cov_Spinner_XRange
        function Cov_XRangeChanged(app, event)
            % lim = sort(event.Value);
            % if lim(1) >= lim(2), lim(2) = lim(1) + 1; end % direction-blind fix
            % app.Cov_Axes.XLim = lim;
            % % app.CovXLim = lim;
            gap    = 1;
            lim    = sort(event.Value);
            
            % bounds = app.Cov_Spinner_XRange.Limits;   % [globalMin globalMax]
            % % Clamp to hard bounds (defensive)
            % lim = [max(bounds(1), lim(1)), min(bounds(2), lim(2))];
            % 
            % % If collapsed/crossed, expand by 1 without exceeding bounds
            % if lim(2) - lim(1) < gap
            %     if lim(1) <= bounds(1),     lim = [bounds(1), bounds(1) + gap];      % low end
            %     elseif lim(2) >= bounds(2), lim = [bounds(2) - gap, bounds(2)];      % high end
            %     else,                       lim = [lim(1), lim(1) + gap];            % middle (default)
            %     end
            % end

            if lim(2) - lim(1) < gap
                hi  = min(lim(1) + gap, app.Cov_Spinner_XRange.Limits(2)); % cap at max
                lim = [hi - gap, hi];                                      % enforce width
                app.Cov_Spinner_XRange.Value = lim;                        % snap slider UI
            end
            app.Cov_Axes.XLim = lim;
            % v2.1: the Min/Max spinners follow the slider (v2 left them at the old values)
            set([app.Cov_Spinner_XMin, app.Cov_Spinner_XMax], 'Limits', [-250 100]);
            [app.Cov_Spinner_XMin.Value, app.Cov_Spinner_XMax.Value] = deal(lim(1), lim(2));
            app.Cov_Spinner_XMin.Limits = [-250, lim(2) - gap]; app.Cov_Spinner_XMax.Limits = [lim(1) + gap, 100];
        end

        % Value changed function: Cov_Spinner_XMax, Cov_Spinner_XMin
        function Cov_XSpinnerChanged(app, event)
            gap = 1;

            % 1) Read + sanitize bounds
            % bounds = sort([app.Cov_Spinner_XMin.Value, app.Cov_Spinner_XMax.Value]);
            % if diff(bounds) == 0, bounds(2) = bounds(1) + gap; end
            xmin = app.Cov_Spinner_XMin.Value;
            xmax = app.Cov_Spinner_XMax.Value;

            % Prevent crossover
            if     event.Source == app.Cov_Spinner_XMin && xmin >= xmax,   xmin = xmax - gap; app.Cov_Spinner_XMin.Value = xmin;
            elseif event.Source == app.Cov_Spinner_XMax && xmax <= xmin,   xmax = xmin + gap; app.Cov_Spinner_XMax.Value = xmax;
            end
            bounds = [xmin xmax];

            % Prevent invalid entry next time (cap limits to [-250 to 100])
            app.Cov_Spinner_XMin.Limits = [-250, xmax - gap];
            app.Cov_Spinner_XMax.Limits = [xmin + gap, 100];

            % 2) Update slider Limits/Value safely (temporary widen avoids invalid-Value errors)
            % 3) Clamp current slider selection into new bounds (or reset if crushed)
            % app.CovSpinnerXRange.Limits = [min(app.CovSpinnerXRange.Limits(1), b(1)), max(app.CovSpinnerXRange.Limits(2), b(2))];
            % app.Cov_Spinner_XRange.Limits = bounds;
            % oldLim = app.Cov_Spinner_XRange.Limits;
            % v2.1: the slider's travel only widens (v2 set it to the selection, so the slider could not move outward again)
            app.Cov_Spinner_XRange.Limits = [min(app.Cov_Spinner_XRange.Limits(1), bounds(1)), max(app.Cov_Spinner_XRange.Limits(2), bounds(2))];
            app.Cov_Spinner_XRange.Value  = bounds;

              % 4) Apply to plot
            app.Cov_Axes.XLim = bounds;
            % app.CovXLim = bounds;
        end

        % Button pushed function: Single_Button_Clim
        function Single_Button_ClimPushed(app, event)
            app.onRangeUIChanged([app.Single_Plot_Cmin.Value, app.Single_Plot_Cmax.Value], 0, "all", true);
        end

        % Value changed function: Button_HPBW
        function Button_HPBWValueChanged(app, event)
            value = app.Button_HPBW.Value;
            
        end

        % Value changed function: Single_Switch_360_180
        function Single_Switch_360_180ValueChanged(app, event)
            % v2.1: redraws the rectangular plots on the chosen φ span (phiSpan) and the cuts (plotCut). v2 compared against
            % '-180° to 180°' (not an item, so never true), never redrew, and overwrote viewTbl, which switching back could not restore.
            app.drawContour();
            app.drawRect3();
            app.applyTicks(); app.applyGrid();
            app.plotCut();
        end

        % Value changed function: Single_Plot_Cstep
        function onCstepChanged(app, event)
            app.applyTicks();   % v2.1: the step sets the colorbar ticks
        end

        % Button pushed function: Single_Button_Reset
        function onReset(app, event)
            % v2.1: the processing parameters back to their start-up values, then re-processed
            app.Single_Spinner_Loss.Value = 0;  app.Single_Spinner_Rw.Value = 6;   app.Single_DropDown_RxPol.Value = 'Auto';
            app.setPtUnit('dBW', 0);
            app.Single_Spinner_R.Value = 1;     app.Single_DropDown_R.Value = 'm';
            if ~isempty(app.stdTbl), app.onProcess(); end
        end

        function onRxSenseChanged(app)
            % v2.1: Rw Sense changed: re-processed now (PLF and polarized gain); 'Same as Ra' turns into the sense it resolves to
            if isempty(app.stdTbl), return; end
            app.refresh();
            app.setStatus(app.Single_StatusBar, sprintf('Rw Sense: <b>%s</b> | PLF and polarized gain updated', app.Single_DropDown_RxPol.Value), true);
        end

        % Value changed function: Single_DropDown_Pt
        function onPtUnitChanged(app, event)
            % v2.1: the unit changes, the power stays (v2 kept the number: 0 dBW became 0 W, i.e. log10(0) = −Inf dBW)
            v = app.Single_Spinner_Pt.Value;
            switch event.PreviousValue
                case 'Watts', dBW = 10 * log10(v);
                case 'dBm',   dBW = v - 30;
                otherwise,    dBW = v;
            end
            app.setPtUnit(app.Single_DropDown_Pt.Value, dBW);
        end

        function setPtUnit(app, unit, dBW)
            % v2.1: Tx power DBW shown in UNIT; in Watts the spinner only takes values > 0
            sp = app.Single_Spinner_Pt;
            sp.Limits = [-Inf Inf]; sp.LowerLimitInclusive = 'on';
            switch unit
                case 'Watts', sp.Value = 10 ^ (dBW / 10); sp.Limits = [0 Inf]; sp.LowerLimitInclusive = 'off';
                case 'dBm',   sp.Value = dBW + 30;
                otherwise,    sp.Value = dBW;
            end
            app.Single_DropDown_Pt.Value = unit;
        end

        % Value changed function: Single_DropDown_Format
        function onFormatChanged(app, event)
            % v2.1: re-reads the 6-column table with the chosen Format; on failure the previous reading stays
            prev = {app.rawTbl, app.ffdBlocks, app.srcUD};
            try
                out = app.readFile(app.filePath, app.Single_DropDown_Format.Value);
                [app.rawTbl, app.ffdBlocks, app.srcUD] = deal(out.rawTbl, out.blocks, out.userData);
                app.Single_DropDown_RxPol.Value = 'Auto';   % a new reading: Auto resolves the sense again
                app.selectBlock(1);
                app.refresh();
                app.setStatus(app.Single_StatusBar, sprintf('Format: <b>%s</b> | POB <b>%.2f dBi</b> | Polarization <b>%s</b>', ...
                    app.Single_DropDown_Format.Items{strcmp(app.Single_DropDown_Format.ItemsData, app.srcUD.format)}, app.POB, app.polLabel), false);
            catch ME
                [app.rawTbl, app.ffdBlocks, app.srcUD] = prev{:};
                app.Single_DropDown_Format.Value = app.srcUD.format;
                app.selectBlock(1); app.refresh();
                uialert(app.UIFigure, sprintf('%s\n(%s line %d)', ME.message, ME.stack(1).name, ME.stack(1).line), 'Format Error', 'Icon','error');
            end
        end
    end

    % Component initialization
    methods (Access = private)

        % Create UIFigure and components
        function createComponents(app)

            % Get the file path for locating images
            pathToMLAPP = fileparts(mfilename('fullpath'));

            % Create UIFigure and hide until all components are created
            app.UIFigure = uifigure('Visible', 'off');
            app.UIFigure.Position = [100 100 1145 753];
            app.UIFigure.Name = 'Antenna Pattern Analyzer Tool – APAT v2.1';
            % app.UIFigure.Icon = fullfile(pathToMLAPP, 'icon.png');
            icon = app.emojiIcon("📡");   % v2.1: the figure icon is an emoji (transparent PNG, rendered once per machine)
            if ~isempty(icon), app.UIFigure.Icon = icon; end

            % Create GridLayout
            app.GridLayout = uigridlayout(app.UIFigure);
            app.GridLayout.ColumnWidth = {'1x'};
            app.GridLayout.RowHeight = {'1x'};

            % Create TabGroup
            app.TabGroup = uitabgroup(app.GridLayout);
            app.TabGroup.Layout.Row = 1;
            app.TabGroup.Layout.Column = 1;

            % Create Tab1_Single
            app.Tab1_Single = uitab(app.TabGroup);
            app.Tab1_Single.Title = 'Process Pattern 📡';

            % Create Single_Grid
            app.Single_Grid = uigridlayout(app.Tab1_Single);
            app.Single_Grid.ColumnWidth = {'1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x'};
            app.Single_Grid.RowHeight = {'fit', '2x', 'fit', '1x', 'fit'};

            % Create Single_Panel_fullPattern
            app.Single_Panel_fullPattern = uipanel(app.Single_Grid);
            app.Single_Panel_fullPattern.TitlePosition = 'centertop';
            app.Single_Panel_fullPattern.Title = 'Full Antenna Pattern';
            app.Single_Panel_fullPattern.Visible = 'off';
            app.Single_Panel_fullPattern.BackgroundColor = [0.9412 0.9412 0.9412];
            app.Single_Panel_fullPattern.Layout.Row = [2 3];
            app.Single_Panel_fullPattern.Layout.Column = [1 6];
            app.Single_Panel_fullPattern.FontWeight = 'bold';

            % Create Single_gridPanel_full
            app.Single_gridPanel_full = uigridlayout(app.Single_Panel_fullPattern);
            app.Single_gridPanel_full.ColumnWidth = {'1x'};
            app.Single_gridPanel_full.RowHeight = {'1x'};

            % Create Single_tabPlots
            app.Single_tabPlots = uitabgroup(app.Single_gridPanel_full);
            app.Single_tabPlots.Layout.Row = 1;
            app.Single_tabPlots.Layout.Column = 1;

            % Create Single_tabContour
            app.Single_tabContour = uitab(app.Single_tabPlots);
            app.Single_tabContour.Title = 'Contour Plot';

            % Create Single_gridContour
            app.Single_gridContour = uigridlayout(app.Single_tabContour);
            app.Single_gridContour.ColumnWidth = {'fit', '1x'};
            app.Single_gridContour.RowHeight = {'fit', '1x', 'fit'};

            % Create Single_Axes_Ctr
            app.Single_Axes_Ctr = uiaxes(app.Single_gridContour);
            title(app.Single_Axes_Ctr, 'Antenna Gain Pattern ')
            xlabel(app.Single_Axes_Ctr, 'Phi (degree)')
            ylabel(app.Single_Axes_Ctr, 'Theta (degree)')
            zlabel(app.Single_Axes_Ctr, 'Z')
            app.Single_Axes_Ctr.XLim = [0 360];
            app.Single_Axes_Ctr.YLim = [0 180];
            app.Single_Axes_Ctr.YDir = 'reverse';
            app.Single_Axes_Ctr.XTick = [0 30 60 90 120 150 180 210 240 270 300 330 360];
            app.Single_Axes_Ctr.YTick = [0 15 30 45 60 75 90 105 120 135 150 165 180];
            app.Single_Axes_Ctr.Box = 'on';
            app.Single_Axes_Ctr.Layout.Row = [1 3];
            app.Single_Axes_Ctr.Layout.Column = 2;
            colormap(app.Single_Axes_Ctr, 'jet')

            % Create Range_Ctr
            app.Range_Ctr = uislider(app.Single_gridContour, 'range');
            app.Range_Ctr.Limits = [-250 100];
            app.Range_Ctr.Orientation = 'vertical';
            app.Range_Ctr.Step = 1;
            app.Range_Ctr.Layout.Row = 2;
            app.Range_Ctr.Layout.Column = 1;
            app.Range_Ctr.Value = [-250 100];

            % Create Range_Ctr_Max
            app.Range_Ctr_Max = uispinner(app.Single_gridContour);
            app.Range_Ctr_Max.Step = 5;
            app.Range_Ctr_Max.Limits = [-250 100];
            app.Range_Ctr_Max.Layout.Row = 1;
            app.Range_Ctr_Max.Layout.Column = 1;
            app.Range_Ctr_Max.Value = 100;

            % Create Range_Ctr_Min
            app.Range_Ctr_Min = uispinner(app.Single_gridContour);
            app.Range_Ctr_Min.Step = 5;
            app.Range_Ctr_Min.Limits = [-250 100];
            app.Range_Ctr_Min.Layout.Row = 3;
            app.Range_Ctr_Min.Layout.Column = 1;
            app.Range_Ctr_Min.Value = -250;

            % Create Single_tabCircular
            app.Single_tabCircular = uitab(app.Single_tabPlots);
            app.Single_tabCircular.Title = 'Circular Contour Plot';

            % Create Single_gridCircular
            app.Single_gridCircular = uigridlayout(app.Single_tabCircular);
            app.Single_gridCircular.ColumnWidth = {'fit', '1x'};
            app.Single_gridCircular.RowHeight = {'fit', '1x', 'fit'};

            % Create Range_Cir
            app.Range_Cir = uislider(app.Single_gridCircular, 'range');
            app.Range_Cir.Limits = [-250 100];
            app.Range_Cir.Orientation = 'vertical';
            app.Range_Cir.Step = 1;
            app.Range_Cir.Layout.Row = 2;
            app.Range_Cir.Layout.Column = 1;
            app.Range_Cir.Value = [-250 100];

            % Create Range_Cir_Max
            app.Range_Cir_Max = uispinner(app.Single_gridCircular);
            app.Range_Cir_Max.Step = 5;
            app.Range_Cir_Max.Limits = [-250 100];
            app.Range_Cir_Max.Layout.Row = 1;
            app.Range_Cir_Max.Layout.Column = 1;
            app.Range_Cir_Max.Value = 100;

            % Create Range_Cir_Min
            app.Range_Cir_Min = uispinner(app.Single_gridCircular);
            app.Range_Cir_Min.Step = 5;
            app.Range_Cir_Min.Limits = [-250 100];
            app.Range_Cir_Min.Layout.Row = 3;
            app.Range_Cir_Min.Layout.Column = 1;
            app.Range_Cir_Min.Value = -250;

            % Create Single_tab3DSpherical
            app.Single_tab3DSpherical = uitab(app.Single_tabPlots);
            app.Single_tab3DSpherical.Title = '3D Spherical Plot';

            % Create Single_grid3dSpherical
            app.Single_grid3dSpherical = uigridlayout(app.Single_tab3DSpherical);
            app.Single_grid3dSpherical.ColumnWidth = {'fit', '1x'};
            app.Single_grid3dSpherical.RowHeight = {'fit', '1x', 'fit'};

            % Create Single_Axes_3dSph
            app.Single_Axes_3dSph = uiaxes(app.Single_grid3dSpherical);
            title(app.Single_Axes_3dSph, '')   % v2.1: titled by Single_Label_3dSphTitle
            xlabel(app.Single_Axes_3dSph, 'Phi (degree)')
            ylabel(app.Single_Axes_3dSph, 'Theta (degree)')
            zlabel(app.Single_Axes_3dSph, 'Z')
            app.Single_Axes_3dSph.XLim = [0 360];
            app.Single_Axes_3dSph.YLim = [0 180];
            app.Single_Axes_3dSph.YDir = 'normal';   % v2.1: 'reverse' mirrored the sphere (+Y drawn before +X)
            app.Single_Axes_3dSph.XTick = [0 30 60 90 120 150 180 210 240 270 300 330 360];
            app.Single_Axes_3dSph.YTick = [0 15 30 45 60 75 90 105 120 135 150 165 180];
            app.Single_Axes_3dSph.Box = 'on';
            app.Single_Axes_3dSph.Layout.Row = [2 3];   % v2.1: row 1 holds its title label
            app.Single_Label_3dSphTitle = uilabel(app.Single_grid3dSpherical, 'Text', '', 'FontWeight', 'bold', 'FontSize', 13, 'HorizontalAlignment', 'center');
            app.Single_Label_3dSphTitle.Layout.Row = 1; app.Single_Label_3dSphTitle.Layout.Column = 2;
            app.Single_Axes_3dSph.Layout.Column = 2;
            colormap(app.Single_Axes_3dSph, 'jet')

            % Create Range_3dSph
            app.Range_3dSph = uislider(app.Single_grid3dSpherical, 'range');
            app.Range_3dSph.Limits = [-250 100];
            app.Range_3dSph.Orientation = 'vertical';
            app.Range_3dSph.Step = 1;
            app.Range_3dSph.Layout.Row = 2;
            app.Range_3dSph.Layout.Column = 1;
            app.Range_3dSph.Value = [-250 100];

            % Create Range_3dSph_Max
            app.Range_3dSph_Max = uispinner(app.Single_grid3dSpherical);
            app.Range_3dSph_Max.Step = 5;
            app.Range_3dSph_Max.Limits = [-250 100];
            app.Range_3dSph_Max.Layout.Row = 1;
            app.Range_3dSph_Max.Layout.Column = 1;
            app.Range_3dSph_Max.Value = 100;

            % Create Range_3dSph_Min
            app.Range_3dSph_Min = uispinner(app.Single_grid3dSpherical);
            app.Range_3dSph_Min.Step = 5;
            app.Range_3dSph_Min.Limits = [-250 100];
            app.Range_3dSph_Min.Layout.Row = 3;
            app.Range_3dSph_Min.Layout.Column = 1;
            app.Range_3dSph_Min.Value = -250;

            % Create Single_tab3DPolar
            app.Single_tab3DPolar = uitab(app.Single_tabPlots);
            app.Single_tab3DPolar.Title = '3D Polar Plot';

            % Create Single_grid3dPolar
            app.Single_grid3dPolar = uigridlayout(app.Single_tab3DPolar);
            app.Single_grid3dPolar.ColumnWidth = {'fit', '1x'};
            app.Single_grid3dPolar.RowHeight = {'fit', '1x', 'fit'};

            % Create Single_Axes_3dPol
            app.Single_Axes_3dPol = uiaxes(app.Single_grid3dPolar);
            title(app.Single_Axes_3dPol, '')   % v2.1: titled by Single_Label_3dPolTitle
            xlabel(app.Single_Axes_3dPol, 'Phi (degree)')
            ylabel(app.Single_Axes_3dPol, 'Theta (degree)')
            zlabel(app.Single_Axes_3dPol, 'Z')
            app.Single_Axes_3dPol.XLim = [0 360];
            app.Single_Axes_3dPol.YLim = [0 180];
            app.Single_Axes_3dPol.YDir = 'normal';   % v2.1: 'reverse' mirrored the pattern (+Y drawn before +X)
            app.Single_Axes_3dPol.XTick = [0 30 60 90 120 150 180 210 240 270 300 330 360];
            app.Single_Axes_3dPol.YTick = [0 15 30 45 60 75 90 105 120 135 150 165 180];
            app.Single_Axes_3dPol.Box = 'on';
            app.Single_Axes_3dPol.Layout.Row = [2 3];   % v2.1: row 1 holds its title label
            app.Single_Label_3dPolTitle = uilabel(app.Single_grid3dPolar, 'Text', '', 'FontWeight', 'bold', 'FontSize', 13, 'HorizontalAlignment', 'center');
            app.Single_Label_3dPolTitle.Layout.Row = 1; app.Single_Label_3dPolTitle.Layout.Column = 2;
            app.Single_Axes_3dPol.Layout.Column = 2;
            colormap(app.Single_Axes_3dPol, 'jet')

            % Create Range_3dPol
            app.Range_3dPol = uislider(app.Single_grid3dPolar, 'range');
            app.Range_3dPol.Limits = [-250 100];
            app.Range_3dPol.Orientation = 'vertical';
            app.Range_3dPol.Step = 1;
            app.Range_3dPol.Layout.Row = 2;
            app.Range_3dPol.Layout.Column = 1;
            app.Range_3dPol.Value = [-250 100];

            % Create Range_3dPol_Max
            app.Range_3dPol_Max = uispinner(app.Single_grid3dPolar);
            app.Range_3dPol_Max.Step = 5;
            app.Range_3dPol_Max.Limits = [-250 100];
            app.Range_3dPol_Max.Layout.Row = 1;
            app.Range_3dPol_Max.Layout.Column = 1;
            app.Range_3dPol_Max.Value = 100;

            % Create Range_3dPol_Min
            app.Range_3dPol_Min = uispinner(app.Single_grid3dPolar);
            app.Range_3dPol_Min.Step = 5;
            app.Range_3dPol_Min.Limits = [-250 100];
            app.Range_3dPol_Min.Layout.Row = 3;
            app.Range_3dPol_Min.Layout.Column = 1;
            app.Range_3dPol_Min.Value = -250;

            % Create Single_tab3DRect
            app.Single_tab3DRect = uitab(app.Single_tabPlots);
            app.Single_tab3DRect.Title = '3D Surface Plot';

            % Create Single_grid3dRect
            app.Single_grid3dRect = uigridlayout(app.Single_tab3DRect);
            app.Single_grid3dRect.ColumnWidth = {'fit', '1x'};
            app.Single_grid3dRect.RowHeight = {'fit', '1x', 'fit'};

            % Create Single_Axes_3dRect
            app.Single_Axes_3dRect = uiaxes(app.Single_grid3dRect);
            title(app.Single_Axes_3dRect, '3D Surface (Rectangular) Plot')
            xlabel(app.Single_Axes_3dRect, 'Phi (degree)')
            ylabel(app.Single_Axes_3dRect, 'Theta (degree)')
            zlabel(app.Single_Axes_3dRect, 'Z')
            app.Single_Axes_3dRect.XLim = [0 360];
            app.Single_Axes_3dRect.YLim = [0 180];
            app.Single_Axes_3dRect.YDir = 'reverse';
            app.Single_Axes_3dRect.XTick = [0 30 60 90 120 150 180 210 240 270 300 330 360];
            app.Single_Axes_3dRect.YTick = [0 15 30 45 60 75 90 105 120 135 150 165 180];
            app.Single_Axes_3dRect.Box = 'on';
            app.Single_Axes_3dRect.Layout.Row = [1 3];
            app.Single_Axes_3dRect.Layout.Column = 2;
            colormap(app.Single_Axes_3dRect, 'jet')

            % Create Range_3dRect
            app.Range_3dRect = uislider(app.Single_grid3dRect, 'range');
            app.Range_3dRect.Limits = [-250 100];
            app.Range_3dRect.Orientation = 'vertical';
            app.Range_3dRect.Step = 1;
            app.Range_3dRect.Layout.Row = 2;
            app.Range_3dRect.Layout.Column = 1;
            app.Range_3dRect.Value = [-250 100];

            % Create Range_3dRect_Max
            app.Range_3dRect_Max = uispinner(app.Single_grid3dRect);
            app.Range_3dRect_Max.Step = 5;
            app.Range_3dRect_Max.Limits = [-250 100];
            app.Range_3dRect_Max.Layout.Row = 1;
            app.Range_3dRect_Max.Layout.Column = 1;
            app.Range_3dRect_Max.Value = 100;

            % Create Range_3dRect_Min
            app.Range_3dRect_Min = uispinner(app.Single_grid3dRect);
            app.Range_3dRect_Min.Step = 5;
            app.Range_3dRect_Min.Limits = [-250 100];
            app.Range_3dRect_Min.Layout.Row = 3;
            app.Range_3dRect_Min.Layout.Column = 1;
            app.Range_3dRect_Min.Value = -250;

            % Create Single_Panel_Rect
            app.Single_Panel_Rect = uipanel(app.Single_Grid);
            app.Single_Panel_Rect.TitlePosition = 'centertop';
            app.Single_Panel_Rect.Title = 'Antenna Pattern Cut';
            app.Single_Panel_Rect.Visible = 'off';
            app.Single_Panel_Rect.BackgroundColor = [0.9412 0.9412 0.9412];
            app.Single_Panel_Rect.Layout.Row = [2 3];
            app.Single_Panel_Rect.Layout.Column = [7 12];
            app.Single_Panel_Rect.FontWeight = 'bold';

            % Create Single_gridPanel_Cut
            app.Single_gridPanel_Cut = uigridlayout(app.Single_Panel_Rect);
            app.Single_gridPanel_Cut.ColumnWidth = {'1x'};
            app.Single_gridPanel_Cut.RowHeight = {'1x'};

            % Create Single_tabCut
            app.Single_tabCut = uitabgroup(app.Single_gridPanel_Cut);
            app.Single_tabCut.Layout.Row = 1;
            app.Single_tabCut.Layout.Column = 1;

            % Create Single_tabPolarPlot
            app.Single_tabPolarPlot = uitab(app.Single_tabCut);
            app.Single_tabPolarPlot.Title = 'Polar Cut Plot';

            % Create Single_Grid_Polar
            app.Single_Grid_Polar = uigridlayout(app.Single_tabPolarPlot);
            app.Single_Grid_Polar.ColumnWidth = {'fit', '0.26x', '1x', '0.23x'};
            app.Single_Grid_Polar.RowHeight = {'fit', '0.25x', '1x', 'fit'};

            % Create Range_Cut
            app.Range_Cut = uislider(app.Single_Grid_Polar, 'range');
            app.Range_Cut.Limits = [-250 100];
            app.Range_Cut.Orientation = 'vertical';
            app.Range_Cut.Step = 1;
            app.Range_Cut.Layout.Row = [2 3];
            app.Range_Cut.Layout.Column = 1;
            app.Range_Cut.Value = [-250 100];

            % Create Button_HPBW
            app.Button_HPBW = uibutton(app.Single_Grid_Polar, 'state');
            app.Button_HPBW.ValueChangedFcn = createCallbackFcn(app, @Button_HPBWValueChanged, true);
            app.Button_HPBW.IconAlignment = 'center';
            app.Button_HPBW.Text = 'HPBW';
            app.Button_HPBW.FontWeight = 'bold';
            app.Button_HPBW.Layout.Row = 1;
            app.Button_HPBW.Layout.Column = 4;

            % Create Label_HPBW
            app.Label_HPBW = uilabel(app.Single_Grid_Polar);
            app.Label_HPBW.HorizontalAlignment = 'center';
            app.Label_HPBW.FontWeight = 'bold';
            app.Label_HPBW.Layout.Row = 2;
            app.Label_HPBW.Layout.Column = 4;
            app.Label_HPBW.Text = '';

            % Create Range_Cut_Min
            app.Range_Cut_Min = uispinner(app.Single_Grid_Polar);
            app.Range_Cut_Min.Step = 5;
            app.Range_Cut_Min.Limits = [-250 100];
            app.Range_Cut_Min.Layout.Row = 4;
            app.Range_Cut_Min.Layout.Column = 1;
            app.Range_Cut_Min.Value = -250;

            % Create Range_Cut_Max
            app.Range_Cut_Max = uispinner(app.Single_Grid_Polar);
            app.Range_Cut_Max.Step = 5;
            app.Range_Cut_Max.Limits = [-250 100];
            app.Range_Cut_Max.Layout.Row = 1;
            app.Range_Cut_Max.Layout.Column = 1;
            app.Range_Cut_Max.Value = 100;

            % Create Button_ExportCut
            app.Button_ExportCut = uibutton(app.Single_Grid_Polar, 'push');
            app.Button_ExportCut.ButtonPushedFcn = createCallbackFcn(app, @exportCut, true);
            app.Button_ExportCut.FontWeight = 'bold';
            app.Button_ExportCut.Layout.Row = 4;
            app.Button_ExportCut.Layout.Column = 4;
            app.Button_ExportCut.Text = 'Export Cut';

            % Create Single_gridEcut
            app.Single_gridEcut = uigridlayout(app.Single_Grid_Polar);
            app.Single_gridEcut.ColumnWidth = {'fit', '1x'};   % v2.1: check box, then its TeX label (a check box has no interpreter)
            app.Single_gridEcut.ColumnSpacing = 2;
            app.Single_gridEcut.RowHeight = {'1x', '1x', '1x'};
            app.Single_gridEcut.Layout.Row = 3;
            app.Single_gridEcut.Layout.Column = 4;
            fields = "\fontname{Helvetica}" + ["E_{Total}", "E_{RHCP}", "E_{LHCP}"];   % v2.1: the legend's names
            for r = 1:3
                l = uilabel(app.Single_gridEcut, 'Interpreter', 'tex', 'Text', fields(r));
                l.Layout.Row = r; l.Layout.Column = 2;
            end

            % Create CheckBox_El
            app.CheckBox_El = uicheckbox(app.Single_gridEcut);
            app.CheckBox_El.Text = '';   % v2.1: its TeX label beside it
            app.CheckBox_El.Layout.Row = 3;
            app.CheckBox_El.Layout.Column = 1;
            app.CheckBox_El.Value = true;

            % Create CheckBox_Er
            app.CheckBox_Er = uicheckbox(app.Single_gridEcut);
            app.CheckBox_Er.Text = '';   % v2.1: its TeX label beside it
            app.CheckBox_Er.Layout.Row = 2;
            app.CheckBox_Er.Layout.Column = 1;
            app.CheckBox_Er.Value = true;

            % Create CheckBox_Et
            app.CheckBox_Et = uicheckbox(app.Single_gridEcut);
            app.CheckBox_Et.Text = '';   % v2.1: its TeX label beside it
            app.CheckBox_Et.Layout.Row = 1;
            app.CheckBox_Et.Layout.Column = 1;
            app.CheckBox_Et.Value = true;

            % Create Single_tabRectPlot
            app.Single_tabRectPlot = uitab(app.Single_tabCut);
            app.Single_tabRectPlot.Title = 'Rectangular Cut Plot';

            % Create Single_gridRect
            app.Single_gridRect = uigridlayout(app.Single_tabRectPlot);

            % Create Single_AxesRect
            app.Single_AxesRect = uiaxes(app.Single_gridRect);
            xlabel(app.Single_AxesRect, 'Theta (degree)')
            ylabel(app.Single_AxesRect, 'Magnitude (dB)')
            zlabel(app.Single_AxesRect, 'Z')
            app.Single_AxesRect.XLim = [0 180];
            app.Single_AxesRect.XTick = [0 15 30 45 60 75 90 105 120 135 150 165 180];
            app.Single_AxesRect.Box = 'on';
            app.Single_AxesRect.Layout.Row = [1 2];
            app.Single_AxesRect.Layout.Column = [1 2];

            % Create Single_DropDown_output
            app.Single_DropDown_output = uidropdown(app.Single_Grid);
            app.Single_DropDown_output.Items = {'Select Output:'};
            app.Single_DropDown_output.ValueChangedFcn = createCallbackFcn(app, @filterOutput, true);
            app.Single_DropDown_output.Visible = 'off';
            app.Single_DropDown_output.Layout.Row = 3;
            app.Single_DropDown_output.Layout.Column = [13 14];
            app.Single_DropDown_output.Value = 'Select Output:';

            % Create Single_tabData
            app.Single_tabData = uitabgroup(app.Single_Grid);
            app.Single_tabData.Visible = 'off';
            app.Single_tabData.Layout.Row = 4;
            app.Single_tabData.Layout.Column = [1 14];

            % Create Single_tabDataOut
            app.Single_tabDataOut = uitab(app.Single_tabData);
            app.Single_tabDataOut.Title = 'Results 📤';
            app.Single_tabDataOut.ButtonDownFcn = createCallbackFcn(app, @Single_tabDataOutButtonDown, true);

            % Create Single_gridDataOut
            app.Single_gridDataOut = uigridlayout(app.Single_tabDataOut);
            app.Single_gridDataOut.ColumnWidth = {'1x'};
            app.Single_gridDataOut.RowHeight = {'1x'};

            % Create Single_Table_DataOut
            app.Single_Table_DataOut = uitable(app.Single_gridDataOut);
            app.Single_Table_DataOut.BackgroundColor = [1 1 1];
            app.Single_Table_DataOut.ColumnName = {'Theta'; 'Phi'; 'E_Total_dB'; 'AR_dB'; 'E_RCP_dB'; 'E_LCP_dB'; 'PLF_dB'; 'Gain_PolCorrected_dB'};
            app.Single_Table_DataOut.ColumnRearrangeable = 'on';
            app.Single_Table_DataOut.RowName = {};
            app.Single_Table_DataOut.ColumnSortable = true;
            app.Single_Table_DataOut.Visible = 'off';
            app.Single_Table_DataOut.Layout.Row = 1;
            app.Single_Table_DataOut.Layout.Column = 1;

            % Create Single_tabDataIn
            app.Single_tabDataIn = uitab(app.Single_tabData);
            app.Single_tabDataIn.Title = 'Input 📥';

            % Create Single_gridDataIn
            app.Single_gridDataIn = uigridlayout(app.Single_tabDataIn);
            app.Single_gridDataIn.ColumnWidth = {'1x'};
            app.Single_gridDataIn.RowHeight = {'1x'};

            % Create Single_Table_DataIn
            app.Single_Table_DataIn = uitable(app.Single_gridDataIn);
            app.Single_Table_DataIn.BackgroundColor = [1 1 1];
            app.Single_Table_DataIn.ColumnName = {'Theta'; 'Phi'; 'E-TH-DB'; 'E-PH-DB'; 'E-TH-DG'; 'E-PH-DG'};
            app.Single_Table_DataIn.ColumnRearrangeable = 'on';
            app.Single_Table_DataIn.RowName = {};
            app.Single_Table_DataIn.ColumnSortable = true;
            app.Single_Table_DataIn.Visible = 'off';
            app.Single_Table_DataIn.Layout.Row = 1;
            app.Single_Table_DataIn.Layout.Column = 1;

            % Create MetadataTab
            app.MetadataTab = uitab(app.Single_tabData);
            app.MetadataTab.Title = 'Metadata 📋';

            % Create Single_gridMetadata
            app.Single_gridMetadata = uigridlayout(app.MetadataTab);
            app.Single_gridMetadata.ColumnWidth = {'1x'};
            app.Single_gridMetadata.RowHeight = {'1x'};

            % Create Single_Table_metadata
            app.Single_Table_metadata = uitable(app.Single_gridMetadata);
            app.Single_Table_metadata.ColumnName = {'Column 1'; 'Column 2'};
            app.Single_Table_metadata.RowName = {};
            app.Single_Table_metadata.Layout.Row = 1;
            app.Single_Table_metadata.Layout.Column = 1;

            % Create Single_Panel_plotControl
            app.Single_Panel_plotControl = uipanel(app.Single_Grid);
            app.Single_Panel_plotControl.Title = 'Plot Control 🎨';
            app.Single_Panel_plotControl.Visible = 'off';
            app.Single_Panel_plotControl.Layout.Row = 2;
            app.Single_Panel_plotControl.Layout.Column = [13 14];

            % Create Single_gridPanel_Ctrl
            app.Single_gridPanel_Ctrl = uigridlayout(app.Single_Panel_plotControl);
            app.Single_gridPanel_Ctrl.RowHeight = {'fit', 'fit', 'fit', 'fit', 'fit', 'fit', 'fit', 'fit', 'fit', 'fit', 'fit', 'fit'};

            % Create ComponentLabel
            app.ComponentLabel = uilabel(app.Single_gridPanel_Ctrl);
            app.ComponentLabel.HorizontalAlignment = 'right';
            app.ComponentLabel.Layout.Row = 1;
            app.ComponentLabel.Layout.Column = 1;
            app.ComponentLabel.Text = 'Component';

            % Create Single_DropDown_Component
            app.Single_DropDown_Component = uidropdown(app.Single_gridPanel_Ctrl);
            app.Single_DropDown_Component.Items = {'Total Gain', 'Etheta Gain', 'Ephi  Gain', 'RHCP Gain', 'LHCP  Gain', 'Axial Ratio', 'Polarized Gain'};
            app.Single_DropDown_Component.ItemsData = {'E_Total_dB', 'E_TH_dB', 'E_PH_dB', 'E_RCP_dB', 'E_LCP_dB', 'AR_dB', 'Gain_PolCorrected_dB'};
            app.Single_DropDown_Component.ValueChangedFcn = createCallbackFcn(app, @onComponentChanged, true);
            app.Single_DropDown_Component.Layout.Row = 1;
            app.Single_DropDown_Component.Layout.Column = 2;
            app.Single_DropDown_Component.Value = 'E_Total_dB';

            % Create CuttypeDropDownLabel
            app.CuttypeDropDownLabel = uilabel(app.Single_gridPanel_Ctrl);
            app.CuttypeDropDownLabel.HorizontalAlignment = 'right';
            app.CuttypeDropDownLabel.Layout.Row = 2;
            app.CuttypeDropDownLabel.Layout.Column = 1;
            app.CuttypeDropDownLabel.Text = 'Cut type';

            % Create Single_DropDown_cutType
            app.Single_DropDown_cutType = uidropdown(app.Single_gridPanel_Ctrl);
            app.Single_DropDown_cutType.Items = {'Phi Cut', 'Theta Cut'};
            app.Single_DropDown_cutType.ValueChangedFcn = createCallbackFcn(app, @Single_DropDown_cutTypeValueChanged, true);
            app.Single_DropDown_cutType.Layout.Row = 2;
            app.Single_DropDown_cutType.Layout.Column = 2;
            app.Single_DropDown_cutType.Value = 'Phi Cut';

            % Create Single_DropDown_cutValue
            app.Single_DropDown_cutValue = uispinner(app.Single_gridPanel_Ctrl);
            app.Single_DropDown_cutValue.Limits = [0 360];
            app.Single_DropDown_cutValue.ValueChangedFcn = createCallbackFcn(app, @onCutChanged, true);
            app.Single_DropDown_cutValue.Layout.Row = 3;
            app.Single_DropDown_cutValue.Layout.Column = 2;

            % Create ColorbarmaxLabel
            app.ColorbarmaxLabel = uilabel(app.Single_gridPanel_Ctrl);
            app.ColorbarmaxLabel.HorizontalAlignment = 'right';
            app.ColorbarmaxLabel.Layout.Row = 5;
            app.ColorbarmaxLabel.Layout.Column = 1;
            app.ColorbarmaxLabel.Text = 'Colorbar max';

            % Create Single_Plot_Cmax
            app.Single_Plot_Cmax = uispinner(app.Single_gridPanel_Ctrl);
            app.Single_Plot_Cmax.Limits = [-250 100];
            app.Single_Plot_Cmax.Layout.Row = 5;
            app.Single_Plot_Cmax.Layout.Column = 2;
            app.Single_Plot_Cmax.Value = 100;

            % Create ColorbarminLabel
            app.ColorbarminLabel = uilabel(app.Single_gridPanel_Ctrl);
            app.ColorbarminLabel.HorizontalAlignment = 'right';
            app.ColorbarminLabel.Layout.Row = 6;
            app.ColorbarminLabel.Layout.Column = 1;
            app.ColorbarminLabel.Text = 'Colorbar min';

            % Create Single_Plot_Cmin
            app.Single_Plot_Cmin = uispinner(app.Single_gridPanel_Ctrl);
            app.Single_Plot_Cmin.Limits = [-250 100];
            app.Single_Plot_Cmin.Layout.Row = 6;
            app.Single_Plot_Cmin.Layout.Column = 2;
            app.Single_Plot_Cmin.Value = -250;

            % Create ColorbarstepLabel
            app.ColorbarstepLabel = uilabel(app.Single_gridPanel_Ctrl);
            app.ColorbarstepLabel.HorizontalAlignment = 'right';
            app.ColorbarstepLabel.Layout.Row = 7;
            app.ColorbarstepLabel.Layout.Column = 1;
            app.ColorbarstepLabel.Text = 'Colorbar step';

            % Create Single_Plot_Cstep
            app.Single_Plot_Cstep = uispinner(app.Single_gridPanel_Ctrl);
            app.Single_Plot_Cstep.Limits = [0 350];
            app.Single_Plot_Cstep.ValueChangedFcn = createCallbackFcn(app, @onCstepChanged, true);   % v2.1: colorbar ticks
            app.Single_Plot_Cstep.Layout.Row = 7;
            app.Single_Plot_Cstep.Layout.Column = 2;

            % Create CutvalueSpinnerLabel
            app.CutvalueSpinnerLabel = uilabel(app.Single_gridPanel_Ctrl);
            app.CutvalueSpinnerLabel.HorizontalAlignment = 'right';
            app.CutvalueSpinnerLabel.Layout.Row = 3;
            app.CutvalueSpinnerLabel.Layout.Column = 1;
            app.CutvalueSpinnerLabel.Text = 'Cut value';

            % Create Single_DropDown_cutField (v2.1) and its label
            app.Single_DropDown_cutField = uidropdown(app.Single_gridPanel_Ctrl, 'Items', {'Circular: RCP/LCP', 'Linear: Etheta/Ephi'}, ...
                'ItemsData', {'Circular', 'Linear'}, 'Tooltip', {'Polarized E-field pair of the cut plots'}, ...
                'ValueChangedFcn', createCallbackFcn(app, @onCutFieldChanged, true));
            app.Single_DropDown_cutField.Layout.Row = 4; app.Single_DropDown_cutField.Layout.Column = 2;
            l = uilabel(app.Single_gridPanel_Ctrl, 'Text', 'Cut Fields', 'HorizontalAlignment', 'right');
            l.Layout.Row = 4; l.Layout.Column = 1;

            % Create Single_gridSwitches (v2.1): the two switches in one grid — label, switch, label in fixed columns,
            % so both switches line up (v2: each switch with its item texts centered in rows 8 and 9, not aligned)
            app.Single_gridSwitches = uigridlayout(app.Single_gridPanel_Ctrl);
            app.Single_gridSwitches.ColumnWidth = {'1x', 60, 'fit'};
            app.Single_gridSwitches.RowHeight = {22, 22};   % v2.1: fixed rows: 'fit' rows of the panel squeezed the switches
            app.Single_gridSwitches.ColumnSpacing = 2;
            app.Single_gridSwitches.RowSpacing = 4;
            app.Single_gridSwitches.Padding = [0 0 0 0];
            app.Single_gridSwitches.Layout.Row = [9 10];
            app.Single_gridSwitches.Layout.Column = [1 2];
            labels = {'E-Plane cut', 'H-Plane cut'; 'φ span: 0° to 360°', '−180° to 180°'};
            for r = 1:2
                for c = [1 3]
                    l = uilabel(app.Single_gridSwitches, 'Text', labels{r, (c + 1) / 2});
                    l.Layout.Row = r; l.Layout.Column = c;
                    if c == 1, l.HorizontalAlignment = 'right'; end
                end
            end

            % Create Single_Switch_EHplane
            app.Single_Switch_EHplane = uiswitch(app.Single_gridSwitches, 'slider');
            app.Single_Switch_EHplane.Items = {'', ''};   % v2.1: texts in the labels beside it
            app.Single_Switch_EHplane.ItemsData = {'E-Plane cut', 'H-Plane cut'};
            app.Single_Switch_EHplane.ValueChangedFcn = createCallbackFcn(app, @Single_Switch_EHplaneValueChanged, true);
            app.Single_Switch_EHplane.Layout.Row = 1;
            app.Single_Switch_EHplane.Layout.Column = 2;
            app.Single_Switch_EHplane.Value = 'E-Plane cut';

            % Create Single_CheckBox_grid (v2.1)
            app.Single_CheckBox_grid = uicheckbox(app.Single_gridPanel_Ctrl);
            app.Single_CheckBox_grid.ValueChangedFcn = @(~, ~) app.applyGrid();
            app.Single_CheckBox_grid.Text = 'Show Grid';
            app.Single_CheckBox_grid.Tooltip = {'Grid lines on the contour, polar-contour, 3D surface and cut plots'};
            app.Single_CheckBox_grid.Layout.Row = 12;
            app.Single_CheckBox_grid.Layout.Column = [1 2];
            app.Single_CheckBox_grid.Value = true;

            % Create Singel_CheckBox_overlayCut
            app.Singel_CheckBox_overlayCut = uicheckbox(app.Single_gridPanel_Ctrl);
            app.Singel_CheckBox_overlayCut.ValueChangedFcn = createCallbackFcn(app, @onOverlayChanged, true);
            app.Singel_CheckBox_overlayCut.Text = 'Overlay Cut on 3D Plot';
            app.Singel_CheckBox_overlayCut.Layout.Row = 11;
            app.Singel_CheckBox_overlayCut.Layout.Column = [1 2];

            % Create Single_Button_Clim
            app.Single_Button_Clim = uibutton(app.Single_gridPanel_Ctrl, 'push');
            app.Single_Button_Clim.ButtonPushedFcn = createCallbackFcn(app, @Single_Button_ClimPushed, true);
            app.Single_Button_Clim.Layout.Row = 8;
            app.Single_Button_Clim.Layout.Column = 2;
            app.Single_Button_Clim.Text = 'Apply';

            % Create AdjustColorbarLabel
            app.AdjustColorbarLabel = uilabel(app.Single_gridPanel_Ctrl);
            app.AdjustColorbarLabel.Layout.Row = 8;
            app.AdjustColorbarLabel.Layout.Column = 1;
            app.AdjustColorbarLabel.Text = 'Adjust Colorbar';

            % Create Single_Switch_360_180
            app.Single_Switch_360_180 = uiswitch(app.Single_gridSwitches, 'slider');
            app.Single_Switch_360_180.Items = {'', ''};   % v2.1: φ span labels beside it ('φ span: 0° to 360°' | '−180° to 180°')
            app.Single_Switch_360_180.ItemsData = {'span: [0° 360°]', '[-180° 180°]'};
            app.Single_Switch_360_180.ValueChangedFcn = createCallbackFcn(app, @Single_Switch_360_180ValueChanged, true);
            app.Single_Switch_360_180.Tooltip = {'φ axis of the rectangular plots and the cuts'};
            app.Single_Switch_360_180.Layout.Row = 2;
            app.Single_Switch_360_180.Layout.Column = 2;
            app.Single_Switch_360_180.Value = 'span: [0° 360°]';

            % Create Single_StatusBar
            app.Single_StatusBar = uilabel(app.Single_Grid);
            app.Single_StatusBar.Layout.Row = 5;
            app.Single_StatusBar.Layout.Column = [1 14];
            app.Single_StatusBar.Interpreter = 'html';
            app.setStatus(app.Single_StatusBar, 'Ready 🚀', false);

            % Create Single_panelParam
            app.Single_panelParam = uipanel(app.Single_Grid);
            app.Single_panelParam.Title = 'Inputs & Parameters 🎛️';
            app.Single_panelParam.Layout.Row = 1;
            app.Single_panelParam.Layout.Column = [1 14];

            % Create Single_gridPanel_Param
            app.Single_gridPanel_Param = uigridlayout(app.Single_panelParam);
            app.Single_gridPanel_Param.ColumnWidth = {'1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x'};
            app.Single_gridPanel_Param.RowHeight = {'1x', '1x', '1x'};

            % Create InputPatternLabel
            app.InputPatternLabel = uilabel(app.Single_gridPanel_Param);
            app.InputPatternLabel.HorizontalAlignment = 'right';
            app.InputPatternLabel.Layout.Row = 1;
            app.InputPatternLabel.Layout.Column = 1;
            app.InputPatternLabel.Text = 'Input Pattern:';

            % Create Single_EditField_Path
            app.Single_EditField_Path = uieditfield(app.Single_gridPanel_Param, 'text');
            app.Single_EditField_Path.Layout.Row = 1;
            app.Single_EditField_Path.Layout.Column = [2 9];

            % Create RxPolLabel
            app.RxPolLabel = uilabel(app.Single_gridPanel_Param);
            app.RxPolLabel.HorizontalAlignment = 'right';
            app.RxPolLabel.Visible = 'off';
            app.RxPolLabel.Layout.Row = 2;
            app.RxPolLabel.Layout.Column = 7;
            app.RxPolLabel.Text = 'Rw Sense';

            % Create Single_DropDown_RxPol
            app.Single_DropDown_RxPol = uidropdown(app.Single_gridPanel_Param);
            app.Single_DropDown_RxPol.Items = {'Same as Ra', 'RHCP', 'LHCP'};   % v2.1: 'Same as Ra' = Auto, resolved per file
            app.Single_DropDown_RxPol.ItemsData = {'Auto', 'RHCP', 'LHCP'};
            app.Single_DropDown_RxPol.Tooltip = {'Sense of the incident wave (AR = Rw) for the PLF'};
            app.Single_DropDown_RxPol.Editable = 'off';   % v2.1: free text fell back to Auto
            app.Single_DropDown_RxPol.Visible = 'off';
            app.Single_DropDown_RxPol.Layout.Row = 2;
            app.Single_DropDown_RxPol.Layout.Column = 8;
            app.Single_DropDown_RxPol.Value = 'Auto';

            % Create IncidentWaveARRwPLFLabel
            app.IncidentWaveARRwPLFLabel = uilabel(app.Single_gridPanel_Param);
            app.IncidentWaveARRwPLFLabel.HorizontalAlignment = 'right';
            app.IncidentWaveARRwPLFLabel.Visible = 'off';
            app.IncidentWaveARRwPLFLabel.Layout.Row = 2;
            app.IncidentWaveARRwPLFLabel.Layout.Column = 4;
            app.IncidentWaveARRwPLFLabel.Text = 'Rw (dB)';

            % Create Single_Spinner_Rw
            app.Single_Spinner_Rw = uispinner(app.Single_gridPanel_Param);
            app.Single_Spinner_Rw.Visible = 'off';
            app.Single_Spinner_Rw.Layout.Row = 2;
            app.Single_Spinner_Rw.Layout.Column = 5;
            app.Single_Spinner_Rw.Value = 6;
            app.Single_Spinner_Rw.Tooltip = {'Axial Ratio of the incident wave for the PLF'};   % v2.1

            % Create LossindBLabel
            app.LossindBLabel = uilabel(app.Single_gridPanel_Param);
            app.LossindBLabel.HorizontalAlignment = 'right';
            app.LossindBLabel.Visible = 'off';
            app.LossindBLabel.Layout.Row = 2;
            app.LossindBLabel.Layout.Column = 1;
            app.LossindBLabel.Text = 'Loss (dB)';

            % Create Single_Spinner_Loss
            app.Single_Spinner_Loss = uispinner(app.Single_gridPanel_Param);
            app.Single_Spinner_Loss.Step = 0.1;
            app.Single_Spinner_Loss.Tooltip = {'Loss (−), or a gain correction (+)'};   % v2.1
            app.Single_Spinner_Loss.Visible = 'off';
            app.Single_Spinner_Loss.Layout.Row = 2;
            app.Single_Spinner_Loss.Layout.Column = 2;

            % Create TransmitPowerLabel
            app.TransmitPowerLabel = uilabel(app.Single_gridPanel_Param);
            app.TransmitPowerLabel.HorizontalAlignment = 'right';
            app.TransmitPowerLabel.Visible = 'off';
            app.TransmitPowerLabel.Layout.Row = 3;
            app.TransmitPowerLabel.Layout.Column = 1;
            app.TransmitPowerLabel.Text = 'Tx Pwr (Pt)';

            % Create Single_Spinner_Pt
            app.Single_Spinner_Pt = uispinner(app.Single_gridPanel_Param);
            app.Single_Spinner_Pt.Visible = 'off';
            app.Single_Spinner_Pt.Layout.Row = 3;
            app.Single_Spinner_Pt.Layout.Column = 2;

            % Create Single_DropDown_Pt
            app.Single_DropDown_Pt = uidropdown(app.Single_gridPanel_Param);
            app.Single_DropDown_Pt.Items = {'dBW', 'dBm', 'Watts'};
            app.Single_DropDown_Pt.ValueChangedFcn = createCallbackFcn(app, @onPtUnitChanged, true);   % v2.1
            app.Single_DropDown_Pt.Visible = 'off';
            app.Single_DropDown_Pt.Layout.Row = 3;
            app.Single_DropDown_Pt.Layout.Column = 3;
            app.Single_DropDown_Pt.Value = 'dBW';

            % Create Single_Button_Load
            app.Single_Button_Load = uibutton(app.Single_gridPanel_Param, 'push');
            app.Single_Button_Load.ButtonPushedFcn = createCallbackFcn(app, @onLoad, true);
            app.Single_Button_Load.FontSize = 14;
            app.Single_Button_Load.FontWeight = 'bold';
            app.Single_Button_Load.Layout.Row = 1;
            app.Single_Button_Load.Layout.Column = 10;
            app.Single_Button_Load.Text = '📂 Load File';

            % Create DistanceLabel
            app.DistanceLabel = uilabel(app.Single_gridPanel_Param);
            app.DistanceLabel.HorizontalAlignment = 'right';
            app.DistanceLabel.Visible = 'off';
            app.DistanceLabel.Layout.Row = 3;
            app.DistanceLabel.Layout.Column = 4;
            app.DistanceLabel.Text = 'Distance';

            % Create Single_Spinner_R
            app.Single_Spinner_R = uispinner(app.Single_gridPanel_Param);
            app.Single_Spinner_R.Visible = 'off';
            app.Single_Spinner_R.Layout.Row = 3;
            app.Single_Spinner_R.Layout.Column = 5;
            app.Single_Spinner_R.Value = 1;

            % Create Single_DropDown_R
            app.Single_DropDown_R = uidropdown(app.Single_gridPanel_Param);
            app.Single_DropDown_R.Items = {'m', 'km'};
            app.Single_DropDown_R.Visible = 'off';
            app.Single_DropDown_R.Layout.Row = 3;
            app.Single_DropDown_R.Layout.Column = 6;
            app.Single_DropDown_R.Value = 'm';

            % Create Single_DropDown_step
            app.Single_DropDown_step = uidropdown(app.Single_gridPanel_Param);
            app.Single_DropDown_step.Items = {'STEP', 'STEP: 1'};
            app.Single_DropDown_step.ValueChangedFcn = createCallbackFcn(app, @stepChanged, true);
            app.Single_DropDown_step.Enable = 'off';
            app.Single_DropDown_step.Visible = 'off';
            app.Single_DropDown_step.Placeholder = 'STEP';
            app.Single_DropDown_step.Layout.Row = 2;
            app.Single_DropDown_step.Layout.Column = 9;
            app.Single_DropDown_step.Value = 'STEP';

            % Create Single_Button_Process
            app.Single_Button_Process = uibutton(app.Single_gridPanel_Param, 'push');
            app.Single_Button_Process.ButtonPushedFcn = createCallbackFcn(app, @onProcess, true);
            app.Single_Button_Process.FontWeight = 'bold';
            app.Single_Button_Process.Layout.Row = 1;
            app.Single_Button_Process.Layout.Column = 11;
            app.Single_Button_Process.Text = '⚙️ Process';

            % Create Single_Button_Coverage
            app.Single_Button_Coverage = uibutton(app.Single_gridPanel_Param, 'push');
            app.Single_Button_Coverage.ButtonPushedFcn = createCallbackFcn(app, @Single_Button_CoveragePushed, true);
            app.Single_Button_Coverage.FontWeight = 'bold';
            app.Single_Button_Coverage.Visible = 'off';
            app.Single_Button_Coverage.Layout.Row = 3;
            app.Single_Button_Coverage.Layout.Column = 11;
            app.Single_Button_Coverage.Text = '📉 Coverage ▶';

            % Create Single_Export_Output
            app.Single_Export_Output = uibutton(app.Single_gridPanel_Param, 'push');
            app.Single_Export_Output.ButtonPushedFcn = createCallbackFcn(app, @exportResults, true);
            app.Single_Export_Output.FontWeight = 'bold';
            app.Single_Export_Output.Visible = 'off';
            app.Single_Export_Output.Layout.Row = 2;
            app.Single_Export_Output.Layout.Column = 10;
            app.Single_Export_Output.Text = '💾 Export Results';

            % Create Single_Export_UAN
            app.Single_Export_UAN = uibutton(app.Single_gridPanel_Param, 'push');
            app.Single_Export_UAN.ButtonPushedFcn = createCallbackFcn(app, @exportUAN, true);
            app.Single_Export_UAN.FontWeight = 'bold';
            app.Single_Export_UAN.Visible = 'off';
            app.Single_Export_UAN.Layout.Row = 2;
            app.Single_Export_UAN.Layout.Column = 11;
            app.Single_Export_UAN.Text = '💾 Export UAN';

            % Create FFDFreqDropDownLabel
            app.FFDFreqDropDownLabel = uilabel(app.Single_gridPanel_Param);
            app.FFDFreqDropDownLabel.HorizontalAlignment = 'right';
            app.FFDFreqDropDownLabel.Enable = 'off';
            app.FFDFreqDropDownLabel.Layout.Row = 3;
            app.FFDFreqDropDownLabel.Layout.Column = 7;
            app.FFDFreqDropDownLabel.Text = 'FFD Freq:';

            % Create Single_DropDown_FFD
            app.Single_DropDown_FFD = uidropdown(app.Single_gridPanel_Param);
            app.Single_DropDown_FFD.Items = {'Frequencies'};
            app.Single_DropDown_FFD.ValueChangedFcn = createCallbackFcn(app, @onFFDChanged, true);
            app.Single_DropDown_FFD.Enable = 'off';
            app.Single_DropDown_FFD.Layout.Row = 3;
            app.Single_DropDown_FFD.Layout.Column = 8;
            app.Single_DropDown_FFD.Value = 'Frequencies';

            % Create FormatDropDownLabel (v2.1)
            app.FormatDropDownLabel = uilabel(app.Single_gridPanel_Param);
            app.FormatDropDownLabel.HorizontalAlignment = 'right';
            app.FormatDropDownLabel.Visible = 'off';
            app.FormatDropDownLabel.Layout.Row = 3;
            app.FormatDropDownLabel.Layout.Column = 7;
            app.FormatDropDownLabel.Text = 'Format:';

            % Create Single_DropDown_Format (v2.1): how a 6-column generic table's columns after θ, φ are read
            app.Single_DropDown_Format = uidropdown(app.Single_gridPanel_Param);
            app.Single_DropDown_Format.Items = {'1: Gain Pattern', '2: Etheta/Ephi — dB magnitude, phase', '3: Etheta/Ephi — real, imaginary', '4: POL1=RCP, POL2=LCP — dB magnitude, phase', '5: POL1=LCP, POL2=RCP — dB magnitude, phase', '6: POL1=RCP, POL2=LCP — real, imaginary', '7: POL1=LCP, POL2=RCP — real, imaginary'};
            app.Single_DropDown_Format.ItemsData = {'gain', 'linear_magphase', 'linear_reim', 'rcp_lcp_magphase', 'lcp_rcp_magphase', 'rcp_lcp_reim', 'lcp_rcp_reim'};
            app.Single_DropDown_Format.ValueChangedFcn = createCallbackFcn(app, @onFormatChanged, true);
            app.Single_DropDown_Format.Visible = 'off';
            app.Single_DropDown_Format.Tooltip = {'How the four columns after θ and φ are read: gain columns, or Eθ/Eφ or RHCP/LHCP fields as dB + phase or real + imaginary'};
            app.Single_DropDown_Format.Layout.Row = 3;
            app.Single_DropDown_Format.Layout.Column = [8 9];
            app.Single_DropDown_Format.Value = 'gain';

            % Create Single_Button_Reset
            app.Single_Button_Reset = uibutton(app.Single_gridPanel_Param, 'push');
            app.Single_Button_Reset.ButtonPushedFcn = createCallbackFcn(app, @onReset, true);   % v2.1: had no callback
            app.Single_Button_Reset.Visible = 'off';
            app.Single_Button_Reset.Layout.Row = 3;
            app.Single_Button_Reset.Layout.Column = 10;
            app.Single_Button_Reset.Text = '🔄 Reset';

            % Create Tab2_Coverage
            app.Tab2_Coverage = uitab(app.TabGroup);
            app.Tab2_Coverage.Title = 'Compute Coverage 📶';

            % Create Cov_Grid
            app.Cov_Grid = uigridlayout(app.Tab2_Coverage);
            app.Cov_Grid.ColumnWidth = {'0.75x', 'fit', '1x', 'fit', '1x'};
            app.Cov_Grid.RowHeight = {'0.25x', '1x', 'fit'};

            % Create Cov_Panel_Param
            app.Cov_Panel_Param = uipanel(app.Cov_Grid);
            app.Cov_Panel_Param.Title = 'Inputs & Parameters 🎛️';
            app.Cov_Panel_Param.Layout.Row = 1;
            app.Cov_Panel_Param.Layout.Column = [1 5];

            % Create Cov_gridPanel_Parm
            app.Cov_gridPanel_Parm = uigridlayout(app.Cov_Panel_Param);
            app.Cov_gridPanel_Parm.ColumnWidth = {'fit', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x', '1x'};
            app.Cov_gridPanel_Parm.RowHeight = {'1x', 'fit', 'fit', 'fit'};

            % Create Cov_ButtonGroup_CovType
            app.Cov_ButtonGroup_CovType = uibuttongroup(app.Cov_gridPanel_Parm);
            app.Cov_ButtonGroup_CovType.SelectionChangedFcn = createCallbackFcn(app, @Cov_ButtonGroup_CovTypeSelectionChanged, true);
            app.Cov_ButtonGroup_CovType.Title = 'Coverage Type';
            app.Cov_ButtonGroup_CovType.Layout.Row = [1 2];
            app.Cov_ButtonGroup_CovType.Layout.Column = [1 2];

            % Create Cov_ButtonGroup_Btn_Spherical
            app.Cov_ButtonGroup_Btn_Spherical = uiradiobutton(app.Cov_ButtonGroup_CovType);
            app.Cov_ButtonGroup_Btn_Spherical.Text = 'Spherical 🌐';
            app.Cov_ButtonGroup_Btn_Spherical.Position = [11 63 91 22];
            app.Cov_ButtonGroup_Btn_Spherical.Value = true;

            % Create Cov_ButtonGroup_Btn_Conical
            app.Cov_ButtonGroup_Btn_Conical = uiradiobutton(app.Cov_ButtonGroup_CovType);
            app.Cov_ButtonGroup_Btn_Conical.Text = 'Conical 🔻';
            app.Cov_ButtonGroup_Btn_Conical.Position = [11 41 82 22];

            % Create Cov_DropDown_Orientation
            app.Cov_DropDown_Orientation = uidropdown(app.Cov_gridPanel_Parm);
            app.Cov_DropDown_Orientation.Items = {'+Z', '-Z', '+X', '-X', '+Y', '-Y'};
            app.Cov_DropDown_Orientation.ValueChangedFcn = createCallbackFcn(app, @Cov_DropDown_OrientationValueChanged, true);
            app.Cov_DropDown_Orientation.Enable = 'off';
            app.Cov_DropDown_Orientation.Layout.Row = 3;
            app.Cov_DropDown_Orientation.Layout.Column = 2;
            app.Cov_DropDown_Orientation.Value = '+Z';

            % Create AntennaPatternEditFieldLabel
            app.AntennaPatternEditFieldLabel = uilabel(app.Cov_gridPanel_Parm);
            app.AntennaPatternEditFieldLabel.HorizontalAlignment = 'right';
            app.AntennaPatternEditFieldLabel.Layout.Row = 1;
            app.AntennaPatternEditFieldLabel.Layout.Column = 3;
            app.AntennaPatternEditFieldLabel.Text = 'Antenna Pattern:';

            % Create Cov_EditField_filePath
            app.Cov_EditField_filePath = uieditfield(app.Cov_gridPanel_Parm, 'text');
            app.Cov_EditField_filePath.Layout.Row = 1;
            app.Cov_EditField_filePath.Layout.Column = [4 8];

            % Create Cov_Button_Load
            app.Cov_Button_Load = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_Load.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_LoadPushed, true);
            app.Cov_Button_Load.Layout.Row = 1;
            app.Cov_Button_Load.Layout.Column = 9;
            app.Cov_Button_Load.Text = '📂 Load File';

            % Create Cov_Button_computeCov
            app.Cov_Button_computeCov = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_computeCov.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_computeCovPushed, true);
            app.Cov_Button_computeCov.FontWeight = 'bold';
            app.Cov_Button_computeCov.Enable = 'off';
            app.Cov_Button_computeCov.Layout.Row = 1;
            app.Cov_Button_computeCov.Layout.Column = 10;
            app.Cov_Button_computeCov.Text = '⚙️ Compute Coverage';

            % Create Cov_Button_Reset
            app.Cov_Button_Reset = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_Reset.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_ResetPushed, true);
            app.Cov_Button_Reset.Enable = 'off';
            app.Cov_Button_Reset.Layout.Row = 2;
            app.Cov_Button_Reset.Layout.Column = 9;
            app.Cov_Button_Reset.Text = '🔄 Reset';

            % Create Cov_Button_Export
            app.Cov_Button_Export = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_Export.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_ExportPushed, true);
            app.Cov_Button_Export.Enable = 'off';
            app.Cov_Button_Export.Layout.Row = 2;
            app.Cov_Button_Export.Layout.Column = 10;
            app.Cov_Button_Export.Text = '💾 Export Results';

            % Create ThresholdMindBSpinnerLabel
            app.ThresholdMindBSpinnerLabel = uilabel(app.Cov_gridPanel_Parm);
            app.ThresholdMindBSpinnerLabel.HorizontalAlignment = 'right';
            app.ThresholdMindBSpinnerLabel.Layout.Row = 2;
            app.ThresholdMindBSpinnerLabel.Layout.Column = 3;
            app.ThresholdMindBSpinnerLabel.Text = 'Threshold  Min (dB):';

            % Create Cov_Spinner_ThreshMin
            app.Cov_Spinner_ThreshMin = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_ThreshMin.Layout.Row = 2;
            app.Cov_Spinner_ThreshMin.Layout.Column = 4;
            app.Cov_Spinner_ThreshMin.Value = -40;

            % Create ThresholdMaxdBSpinnerLabel
            app.ThresholdMaxdBSpinnerLabel = uilabel(app.Cov_gridPanel_Parm);
            app.ThresholdMaxdBSpinnerLabel.HorizontalAlignment = 'right';
            app.ThresholdMaxdBSpinnerLabel.Layout.Row = 2;
            app.ThresholdMaxdBSpinnerLabel.Layout.Column = 5;
            app.ThresholdMaxdBSpinnerLabel.Text = 'Threshold  Max (dB):';

            % Create Cov_Spinner_ThreshMax
            app.Cov_Spinner_ThreshMax = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_ThreshMax.Layout.Row = 2;
            app.Cov_Spinner_ThreshMax.Layout.Column = 6;
            app.Cov_Spinner_ThreshMax.Value = 10;

            % Create StepdBSpinnerLabel
            app.StepdBSpinnerLabel = uilabel(app.Cov_gridPanel_Parm);
            app.StepdBSpinnerLabel.HorizontalAlignment = 'right';
            app.StepdBSpinnerLabel.Layout.Row = 2;
            app.StepdBSpinnerLabel.Layout.Column = 7;
            app.StepdBSpinnerLabel.Text = 'Step (dB):';

            % Create Cov_Spinner_Step
            app.Cov_Spinner_Step = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_Step.Layout.Row = 2;
            app.Cov_Spinner_Step.Layout.Column = 8;
            app.Cov_Spinner_Step.Value = 1;

            % Create ConeSpinnerLabel
            app.ConeSpinnerLabel = uilabel(app.Cov_gridPanel_Parm);
            app.ConeSpinnerLabel.HorizontalAlignment = 'right';
            app.ConeSpinnerLabel.Enable = 'off';
            app.ConeSpinnerLabel.Layout.Row = 3;
            app.ConeSpinnerLabel.Layout.Column = 3;
            app.ConeSpinnerLabel.Text = 'Cone θ₀ (°):';

            % Create Cov_Spinner_ConeTH
            app.Cov_Spinner_ConeTH = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_ConeTH.FontWeight = 'bold';
            app.Cov_Spinner_ConeTH.Enable = 'off';
            app.Cov_Spinner_ConeTH.Layout.Row = 3;
            app.Cov_Spinner_ConeTH.Layout.Column = 4;

            % Create ConeLabel
            app.ConeLabel = uilabel(app.Cov_gridPanel_Parm);
            app.ConeLabel.HorizontalAlignment = 'right';
            app.ConeLabel.Enable = 'off';
            app.ConeLabel.Layout.Row = 3;
            app.ConeLabel.Layout.Column = 5;
            app.ConeLabel.Text = 'Cone φ₀ (°):';

            % Create Cov_Spinner_ConePH
            app.Cov_Spinner_ConePH = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_ConePH.FontWeight = 'bold';
            app.Cov_Spinner_ConePH.Enable = 'off';
            app.Cov_Spinner_ConePH.Layout.Row = 3;
            app.Cov_Spinner_ConePH.Layout.Column = 6;

            % Create ConeAngleLabel
            app.ConeAngleLabel = uilabel(app.Cov_gridPanel_Parm);
            app.ConeAngleLabel.HorizontalAlignment = 'right';
            app.ConeAngleLabel.Enable = 'off';
            app.ConeAngleLabel.Layout.Row = 3;
            app.ConeAngleLabel.Layout.Column = 7;
            app.ConeAngleLabel.Text = 'Cone Angle α (°):';

            % Create Cov_Spinner_ConeAng
            app.Cov_Spinner_ConeAng = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_ConeAng.Limits = [0 360];
            app.Cov_Spinner_ConeAng.FontWeight = 'bold';
            app.Cov_Spinner_ConeAng.Enable = 'off';
            app.Cov_Spinner_ConeAng.Layout.Row = 3;
            app.Cov_Spinner_ConeAng.Layout.Column = 8;
            app.Cov_Spinner_ConeAng.Value = 45;

            % Create Cov_Button_Clear
            app.Cov_Button_Clear = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_Clear.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_ClearPushed, true);
            app.Cov_Button_Clear.Enable = 'off';
            app.Cov_Button_Clear.Layout.Row = 3;
            app.Cov_Button_Clear.Layout.Column = 9;
            app.Cov_Button_Clear.Text = '🧹 Clear DataTips';

            % Create Cov_Button_toMain
            app.Cov_Button_toMain = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_toMain.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_toMainPushed, true);
            app.Cov_Button_toMain.Layout.Row = 3;
            app.Cov_Button_toMain.Layout.Column = 10;
            app.Cov_Button_toMain.Text = '📊 To Main ◀ ';

            % Create Cov_Spinner_XMinLabel
            app.Cov_Spinner_XMinLabel = uilabel(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_XMinLabel.HorizontalAlignment = 'right';
            app.Cov_Spinner_XMinLabel.Enable = 'off';
            app.Cov_Spinner_XMinLabel.Layout.Row = 4;
            app.Cov_Spinner_XMinLabel.Layout.Column = 3;
            app.Cov_Spinner_XMinLabel.Text = 'Cov @ (dBi):';

            % Create Cov_Spinner_queryCov
            app.Cov_Spinner_queryCov = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_queryCov.Enable = 'off';
            app.Cov_Spinner_queryCov.Layout.Row = 4;
            app.Cov_Spinner_queryCov.Layout.Column = 4;

            % Create ThreshLabel
            app.ThreshLabel = uilabel(app.Cov_gridPanel_Parm);
            app.ThreshLabel.HorizontalAlignment = 'right';
            app.ThreshLabel.Enable = 'off';
            app.ThreshLabel.Layout.Row = 4;
            app.ThreshLabel.Layout.Column = 6;
            app.ThreshLabel.Text = 'Thresh @ (%):';

            % Create Cov_Spinner_queryThresh
            app.Cov_Spinner_queryThresh = uispinner(app.Cov_gridPanel_Parm);
            app.Cov_Spinner_queryThresh.Enable = 'off';
            app.Cov_Spinner_queryThresh.Layout.Row = 4;
            app.Cov_Spinner_queryThresh.Layout.Column = 7;
            app.Cov_Spinner_queryThresh.Value = 50;

            % Create Cov_DropDown_FormatLabel (v2.1)
            app.Cov_DropDown_FormatLabel = uilabel(app.Cov_gridPanel_Parm);
            app.Cov_DropDown_FormatLabel.HorizontalAlignment = 'right';
            app.Cov_DropDown_FormatLabel.Visible = 'off';
            app.Cov_DropDown_FormatLabel.Layout.Row = 4;
            app.Cov_DropDown_FormatLabel.Layout.Column = 9;
            app.Cov_DropDown_FormatLabel.Text = 'Format:';

            % Create Cov_DropDown_Format (v2.1): as the main tab's, for a 6-column generic table loaded here
            app.Cov_DropDown_Format = uidropdown(app.Cov_gridPanel_Parm);
            app.Cov_DropDown_Format.Items = {'1: Gain Pattern', '2: Etheta/Ephi — dB magnitude, phase', '3: Etheta/Ephi — real, imaginary', '4: POL1=RCP, POL2=LCP — dB magnitude, phase', '5: POL1=LCP, POL2=RCP — dB magnitude, phase', '6: POL1=RCP, POL2=LCP — real, imaginary', '7: POL1=LCP, POL2=RCP — real, imaginary'};
            app.Cov_DropDown_Format.ItemsData = {'gain', 'linear_magphase', 'linear_reim', 'rcp_lcp_magphase', 'lcp_rcp_magphase', 'rcp_lcp_reim', 'lcp_rcp_reim'};
            app.Cov_DropDown_Format.ValueChangedFcn = createCallbackFcn(app, @onCovFormatChanged, true);
            app.Cov_DropDown_Format.Visible = 'off';
            app.Cov_DropDown_Format.Tooltip = {'How the four columns after θ and φ are read: gain columns, or Eθ/Eφ or RHCP/LHCP fields as dB + phase or real + imaginary'};
            app.Cov_DropDown_Format.Layout.Row = 4;
            app.Cov_DropDown_Format.Layout.Column = 10;
            app.Cov_DropDown_Format.Value = 'gain';

            % Create Cov_DropDown_ComponentLabel
            app.Cov_DropDown_ComponentLabel = uilabel(app.Cov_gridPanel_Parm);
            app.Cov_DropDown_ComponentLabel.Enable = 'off';
            app.Cov_DropDown_ComponentLabel.Layout.Row = 4;
            app.Cov_DropDown_ComponentLabel.Layout.Column = 1;
            app.Cov_DropDown_ComponentLabel.Text = 'Component:';

            % Create Cov_DropDown_Component
            app.Cov_DropDown_Component = uidropdown(app.Cov_gridPanel_Parm);
            app.Cov_DropDown_Component.Items = {'E_Total_dB'};
            app.Cov_DropDown_Component.ValueChangedFcn = createCallbackFcn(app, @Cov_DropDown_ComponentValueChanged, true);
            app.Cov_DropDown_Component.Enable = 'off';
            app.Cov_DropDown_Component.Layout.Row = 4;
            app.Cov_DropDown_Component.Layout.Column = 2;
            app.Cov_DropDown_Component.Value = 'E_Total_dB';

            % Create Cov_Button_queryCov
            app.Cov_Button_queryCov = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_queryCov.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_queryCovPushed, true);
            app.Cov_Button_queryCov.Enable = 'off';
            app.Cov_Button_queryCov.Layout.Row = 4;
            app.Cov_Button_queryCov.Layout.Column = 5;
            app.Cov_Button_queryCov.Text = '⯐ Query Coverage';

            % Create Cov_Button_queryThresh
            app.Cov_Button_queryThresh = uibutton(app.Cov_gridPanel_Parm, 'push');
            app.Cov_Button_queryThresh.ButtonPushedFcn = createCallbackFcn(app, @Cov_Button_queryThreshPushed, true);
            app.Cov_Button_queryThresh.Enable = 'off';
            app.Cov_Button_queryThresh.Layout.Row = 4;
            app.Cov_Button_queryThresh.Layout.Column = 8;
            app.Cov_Button_queryThresh.Text = '🔍︎ Query Threshold';

            % Create Cov_DropDown_OrientationLabel
            app.Cov_DropDown_OrientationLabel = uilabel(app.Cov_gridPanel_Parm);
            app.Cov_DropDown_OrientationLabel.Enable = 'off';
            app.Cov_DropDown_OrientationLabel.Layout.Row = 3;
            app.Cov_DropDown_OrientationLabel.Layout.Column = 1;
            app.Cov_DropDown_OrientationLabel.Text = 'Orientation 🧭:';

            % Create Cov_StatusBar
            app.Cov_StatusBar = uilabel(app.Cov_Grid);
            app.Cov_StatusBar.Layout.Row = 3;
            app.Cov_StatusBar.Layout.Column = [1 5];
            app.Cov_StatusBar.Interpreter = 'html';
            app.setStatus(app.Cov_StatusBar, 'Ready 🚀', false);

            % Create Cov_Panel_Results
            app.Cov_Panel_Results = uipanel(app.Cov_Grid);
            app.Cov_Panel_Results.Title = 'Results';
            app.Cov_Panel_Results.Visible = 'off';
            app.Cov_Panel_Results.Layout.Row = 2;
            app.Cov_Panel_Results.Layout.Column = [1 5];

            % Create GridLayout2
            app.GridLayout2 = uigridlayout(app.Cov_Panel_Results);
            app.GridLayout2.ColumnWidth = {'1x', 'fit', '1x', 'fit', '1x'};
            app.GridLayout2.RowHeight = {'1x', 'fit'};

            % Create Cov_Axes
            app.Cov_Axes = uiaxes(app.GridLayout2);
            title(app.Cov_Axes, 'Coverage vs Threshold')
            xlabel(app.Cov_Axes, 'Threshold (dB)')
            ylabel(app.Cov_Axes, 'Coverage (%)')
            zlabel(app.Cov_Axes, 'Z')
            app.Cov_Axes.XLim = [-40 10];
            app.Cov_Axes.Layout.Row = 1;
            app.Cov_Axes.Layout.Column = [2 4];

            % Create Cov_Tree
            app.Cov_Tree = uitree(app.GridLayout2, 'checkbox');
            app.Cov_Tree.SelectionChangedFcn = createCallbackFcn(app, @Cov_TreeSelectionChanged, true);
            app.Cov_Tree.Layout.Row = [1 2];
            app.Cov_Tree.Layout.Column = 1;

            % Create Cov_TreeNode_Results
            app.Cov_TreeNode_Results = uitreenode(app.Cov_Tree);
            app.Cov_TreeNode_Results.Text = 'Coverage Results';

            % Assign Checked Nodes
            app.Cov_Tree.CheckedNodesChangedFcn = createCallbackFcn(app, @Cov_TreeCheckedNodesChanged, true);

            % Create Cov_Tabel
            app.Cov_Tabel = uitable(app.GridLayout2);
            app.Cov_Tabel.ColumnName = {'Threshold (dB)'; 'Coverage %'};
            app.Cov_Tabel.RowName = {};
            app.Cov_Tabel.Layout.Row = [1 2];
            app.Cov_Tabel.Layout.Column = 5;

            % Create Cov_Spinner_XRange
            app.Cov_Spinner_XRange = uislider(app.GridLayout2, 'range');
            app.Cov_Spinner_XRange.Limits = [-40 10];
            app.Cov_Spinner_XRange.ValueChangedFcn = createCallbackFcn(app, @Cov_XRangeChanged, true);
            app.Cov_Spinner_XRange.ValueChangingFcn = createCallbackFcn(app, @Cov_XRangeChanged, true);
            app.Cov_Spinner_XRange.Layout.Row = 2;
            app.Cov_Spinner_XRange.Layout.Column = 3;
            app.Cov_Spinner_XRange.Value = [-40 10];

            % Create Cov_Spinner_XMax
            app.Cov_Spinner_XMax = uispinner(app.GridLayout2);
            app.Cov_Spinner_XMax.ValueChangedFcn = createCallbackFcn(app, @Cov_XSpinnerChanged, true);
            app.Cov_Spinner_XMax.Layout.Row = 2;
            app.Cov_Spinner_XMax.Layout.Column = 4;
            app.Cov_Spinner_XMax.Value = 10;

            % Create Cov_Spinner_XMin
            app.Cov_Spinner_XMin = uispinner(app.GridLayout2);
            app.Cov_Spinner_XMin.ValueChangedFcn = createCallbackFcn(app, @Cov_XSpinnerChanged, true);
            app.Cov_Spinner_XMin.Layout.Row = 2;
            app.Cov_Spinner_XMin.Layout.Column = 2;
            app.Cov_Spinner_XMin.Value = -40;

            % Show the figure after all components are created
            app.UIFigure.WindowState = 'maximized';   % open maximized (user's setting, restored)
            app.UIFigure.Visible = 'on';
        end
    end

    % App creation and deletion
    methods (Access = public)

        % Construct app
        function app = APAT_v2_1

            % Create UIFigure and components
            createComponents(app)

            % Register the app with App Designer
            registerApp(app, app.UIFigure)

            % Execute the startup function
            runStartupFcn(app, @startupFcn)

            if nargout == 0
                clear app
            end
        end

        % Code that executes before app deletion
        function delete(app)

            % v2.1: the status timer goes with the app
            if ~isempty(app.statusTimer) && isvalid(app.statusTimer), stop(app.statusTimer); delete(app.statusTimer); end

            % Delete UIFigure when app is deleted
            delete(app.UIFigure)
        end
    end
end