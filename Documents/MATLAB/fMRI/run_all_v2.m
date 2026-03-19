%==========================================================================
%  タスクfMRI自動前処理・解析スクリプト (改良版)
%  Task fMRI Preprocessing and Analysis Script (Improved)
%  
%  機能:
%  - GUIによる患者フォルダの複数選択
%  - スライスタイミング補正、Realignment、コレジストレーション
%  - 解剖学的画像の処理（セグメンテーション、正規化）
%  - ノイズ除去（CSF/WM/運動パラメータの回帰）
%  - GLM統計解析
%  
%  更新: 2024
%  元版: Dec. 7, 2015
% ==========================================================================

%% セクション1: 初期設定
% --- 1.0 SPMパスのクリーンアップ ---
fprintf('--- SPMパスの設定 ---\n');

% 全てのSPM関連パスを強制削除
p = path;
paths = strsplit(p, pathsep);
% 'spm'を含むパスを全て削除
spm_paths = paths(contains(lower(paths), 'spm'));
for i = 1:length(spm_paths)
    rmpath(spm_paths{i});
end
fprintf('  既存のSPMパス（%d個）を削除\n', length(spm_paths));

% クラスをクリア
clear all;
close all;
clc;

% 正しいSPM8のパスを設定
spm_path = 'c:\spm';  % spms.mと同じ設定
spm8_dir = fullfile(spm_path, 'spm8');

if ~exist(spm8_dir, 'dir')
    error('SPM8が見つかりません: %s\nディレクトリを確認してください。', spm8_dir);
end

addpath(spm8_dir);
fprintf('  SPM8を追加: %s\n', spm8_dir);

fprintf('  確認: %s が読み込まれました\n\n', spm('ver'));

%% セクション2: 患者フォルダの選択（GUI）
% ==========================================================================
fprintf('--- 患者フォルダの選択 ---\n');
fprintf('解析したい患者のpreprocフォルダを選択してください。\n');
fprintf('複数選択する場合は、ダイアログを繰り返し開きます。\n');
fprintf('選択を終了する場合は「キャンセル」を押してください。\n\n');

dlist = {};  % 患者フォルダリスト
ctr = 1;

while true
    % フォルダ選択ダイアログを表示
    selectedDir = uigetdir('', sprintf('患者フォルダ %d を選択 (キャンセルで終了)', ctr));
    
    if selectedDir == 0
        % キャンセルが押された場合
        break;
    end
    
    % 選択されたフォルダをリストに追加
    dlist{ctr} = selectedDir;
    fprintf('  [%d] %s\n', ctr, selectedDir);
    ctr = ctr + 1;
    
    % 続けて選択するか確認
    answer = questdlg('さらに患者フォルダを追加しますか？', ...
                      '患者選択', ...
                      '追加する', '終了', '追加する');
    
    if strcmp(answer, '終了') || isempty(answer)
        break;
    end
end

numSubj = length(dlist);

if numSubj == 0
    error('患者フォルダが選択されませんでした。処理を中止します。');
end

fprintf('\n合計 %d 名の患者が選択されました。\n', numSubj);
fprintf('処理を開始します...\n\n');


%% セクション3: メイン処理ループ（各患者）
% ==========================================================================
tic;  % 処理時間計測開始

for ctr = 1:numSubj
    fprintf('\n\n');
    fprintf('==========================================================\n');
    fprintf('  患者 %d/%d の処理開始\n', ctr, numSubj);
    fprintf('==========================================================\n');
    
    % 患者フォルダのパス取得
    subjDir = dlist{ctr};
    fprintf('処理中: %s\n\n', subjDir);
    
    
    %% --- 3.1 必要なファイルのコピー ---
    fprintf('--- ステップ1: ファイルのコピー ---\n');
    
    % 解剖学的画像（T1）のコピー
    fn = fullfile(subjDir,'anat.nii');
    afn = abk_addpref(fn,'r');  % ranat.niiとして保存
    if exist(fn,'file') ~= 2
        fprintf('警告: anat.niiが見つかりません: %s\n', fn);
        fprintf('この患者をスキップします。\n');
        continue;
    end
    copyfile(fn,afn);
    fprintf('  解剖学的画像をコピー: ranat.nii\n');
    
    % ROIファイルのコピー（ノイズ除去用）
    roiFiles = {
        'noise_csf.nii'    % 脳脊髄液ROI
        'noise_wm.nii'     % 白質ROI
        'noise_gs.nii'     % 全脳ROI
        'brain_mask.nii'   % 脳マスク
    };
    
    for i = 1:length(roiFiles)
        fn = fullfile(abk_config('roidir'), roiFiles{i});
        destFn = fullfile(subjDir, roiFiles{i});
        
        if exist(fn,'file') ~= 2
            fprintf('エラー: ROIファイルが見つかりません: %s\n', fn);
            error('必要なROIファイルが存在しません。');
        end
        copyfile(fn, destFn);
    end
    
    csf = fullfile(subjDir,'noise_csf.nii');
    wmf = fullfile(subjDir,'noise_wm.nii');
    gsf = fullfile(subjDir,'noise_gs.nii');
    bmf = fullfile(subjDir,'brain_mask.nii');
    fprintf('  ROIファイルをコピー完了\n\n');
    
    
    %% --- 3.2 スライスタイミング補正とRealignment ---
    fprintf('--- ステップ2: スライスタイミング補正とRealignment ---\n');
    
    numvol = zeros(numData,1);      % 各データのボリューム数
    numslices = zeros(numData,1);   % 各データのスライス数
    TRval = zeros(numData,1);       % 各データのTR値
    
    jobfile = {fullfile(scriptDir,'realign_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(7, nrun);
    
    for i = 1:numData
        fprintf('  処理中: %s\n', dataId{i});
        
        % 入力ファイルの確認
        ifn = fullfile(subjDir,[dataId{i} '.nii']);    
        if exist(ifn,'file') ~= 2
            fprintf('    警告: ファイルが見つかりません: %s\n', ifn);
            fprintf('    このタスクをスキップします。\n');
            continue;
        end

        % 画像ヘッダーの読み込み
        vol = spm_vol(ifn);
        nvol = length(vol);
        numvol(i) = nvol;
        
        tr = vol(1).private.timing.tspace;  % TR（繰り返し時間）
        TRval(i) = tr;
        
        nslices = vol(1).dim(3);  % スライス数
        numslices(i) = nslices;
        
        fprintf('    ボリューム数: %d, スライス数: %d, TR: %.2f秒\n', ...
                nvol, nslices, tr);
        
        % 最初のN個のボリュームを削除（定常状態待機）
        try
            abk_trim4D(ifn, offset);
            fprintf('    最初の%dボリュームを削除\n', offset);
        catch
            fprintf('    エラー: abk_trim4Dの実行に失敗: %s\n', ifn);
            continue;
        end

        % スライスタイミング補正とRealignmentのパラメータ設定
        nv = nvol - offset;
        xfnames = cell(nv,1);
        for j = 1:nv
            str = sprintf('x%s.nii,%d', dataId{i}, j);
            xfnames{j,1} = fullfile(subjDir, str);
        end
        
        inputs{1,1} = xfnames;                    % 入力画像
        inputs{2,1} = nslices;                    % スライス数
        inputs{3,1} = tr;                         % TR
        inputs{4,1} = tr - (tr/nslices);         % TA（取得時間）
        inputs{5,1} = 1:nslices;                 % スライス順序（ascending）
        inputs{6,1} = ceil(nslices/2.0);        % 参照スライス
        
        % バッチジョブの実行
        try
            spm_jobman('serial', jobs, '', inputs{:});
            fprintf('    スライスタイミング補正とRealignment完了\n');
        catch
            fprintf('    エラー: realign_jobの実行に失敗: %s\n', ifn);
        end
    end
    fprintf('ステップ2完了\n\n');
    
    
    %% --- 3.3 平均安静時画像へのコレジストレーション ---
    fprintf('--- ステップ3: コレジストレーションとスムージング ---\n');
    
    % 平均安静時画像のリスライス
    fn = fullfile(subjDir,'meanaxresting.nii');
    rfn = abk_addpref(fn,'rs_');  % rs_meanaxresting.nii
    
    try
        abk_reslice(fn);
        fprintf('  平均安静時画像をリスライス: %s\n', rfn);
    catch        
        fprintf('  エラー: abk_resliceの実行に失敗: %s\n', fn);
        continue;
    end
    
    % 各タスクデータのコレジストレーションとスムージング
    jobfile = {fullfile(scriptDir,'coreg_smooth_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(3, nrun);
    inputs{1,1} = cellstr(rfn);  % 参照画像（平均安静時）
    
    for i = 1:numData
        fprintf('  処理中: %s\n', dataId{i});
        
        ifn = fullfile(subjDir,[dataId{i} '.nii']);
        mfn = abk_addpref(ifn,'meanax');  % meanaxXXX.nii（平均画像）
        inputs{2,1} = cellstr(mfn);
        
        fn = abk_addpref(ifn,'ax');  % axXXX.nii（補正済み画像）
        if exist(fn,'file') ~= 2
            fprintf('    警告: ファイルが見つかりません: %s\n', fn);
            continue;
        end
        
        % 4Dファイルの各ボリュームを指定
        nv = numvol(i) - offset;
        fnames = cell(nv,1);
        for j = 1:nv
            fnames{j,1} = sprintf('%s,%d', fn, j);
        end
        inputs{3,1} = fnames;
                        
        % バッチジョブの実行
        try
            spm_jobman('serial', jobs, '', inputs{:});
            fprintf('    コレジストレーションとスムージング完了\n');
        catch
            fprintf('    エラー: coreg_smooth_jobの実行に失敗: %s\n', fn);
        end
    end
    fprintf('ステップ3完了\n\n');
    
    
    %% --- 3.4 解剖学的画像の処理 ---
    fprintf('--- ステップ4: 解剖学的画像の処理 ---\n');
    fprintf('  セグメンテーション、正規化、コレジストレーション\n');
    
    jobfile = {fullfile(scriptDir,'proc_anat_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(7, nrun);
    
    mfn = abk_addpref(afn,'m');  % mranat.nii（セグメント後）
    inputs{1,1} = cellstr(rfn);  % 参照画像
    inputs{2,1} = cellstr(afn);  % 解剖学的画像
    inputs{3,1} = tpmFn;         % SPM組織確率マップ
    
    % 正規化するROIファイル
    fnames = cell(4,1);    
    fnames{1,1} = csf;
    fnames{2,1} = wmf;
    fnames{3,1} = gsf;
    fnames{4,1} = bmf;
    inputs{4,1} = fnames;
    
    inputs{5,1} = 1.5 * spm_get_bbox(afn);  % バウンディングボックス
    inputs{6,1} = cellstr(rfn);              % 空間定義画像
    fnames = abk_addpref(fnames,'w');        % 正規化後のROI
    fnames{5,1} = mfn;
    inputs{7,1} = fnames;

    % バッチジョブの実行
    try
        spm_jobman('serial', jobs, '', inputs{:});
        fprintf('  解剖学的画像の処理完了\n');
    catch
        fprintf('  エラー: proc_anat_jobの実行に失敗\n');
        continue;
    end
    fprintf('ステップ4完了\n\n');
        
    
    %% --- 3.5 ノイズ除去（クリーンアップ）---
    fprintf('--- ステップ5: ノイズ除去（CSF/WM/運動パラメータの回帰）---\n');
    
    opt.CSFfn = abk_addpref(csf,'rw');   % 正規化+コレジ後のCSF ROI
    opt.WMfn = abk_addpref(wmf,'rw');    % 正規化+コレジ後のWM ROI
    opt.maskfn = abk_addpref(bmf,'rw');  % 正規化+コレジ後の脳マスク
    
    for i = 1:numData
        fprintf('  処理中: %s\n', dataId{i});
        
        ifn = fullfile(subjDir,[dataId{i} '.nii']);
        infn = abk_addpref(ifn,'srax');  % コレジ+スムージング後
        
        if exist(infn,'file') ~= 2
            fprintf('    警告: ファイルが見つかりません: %s\n', infn);
            continue;
        end
        
        % 運動パラメータファイル
        opt.rparam = fullfile(subjDir, ['rp_ax' dataId{i} '.txt']);
        
        try
            abk_cleanup(infn, opt);
            fprintf('    ノイズ除去完了\n');
        catch
            fprintf('    エラー: abk_cleanupの実行に失敗: %s\n', infn);
        end
    end
    fprintf('ステップ5完了\n\n');
    
    
    %% --- 3.6 GLM統計解析 ---
    fprintf('--- ステップ6: GLM統計解析 ---\n');
    
    jobfile = {fullfile(scriptDir,'ln_GLM_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(3, nrun);
    
    % 安静時データはスキップ（タスクデータのみ解析）
    for i = 2:numData
        fprintf('  処理中: %s\n', dataId{i});
        
        ifn = fullfile(subjDir,[dataId{i} '.nii']);
        fn = abk_addpref(ifn,'srax');
        
        if exist(fn,'file') ~= 2
            fprintf('    警告: ファイルが見つかりません: %s\n', fn);
            continue;
        end
        
        % 結果保存ディレクトリの作成
        dn = fullfile(subjDir, resDir, dataId{i});
        abk_mkspmdir(dn);
        inputs{1,1} = cellstr(dn);
        
        % 4Dファイルの各ボリュームを指定
        nv = numvol(i) - offset;
        fnames = cell(nv,1);
        for j = 1:nv
            fnames{j,1} = sprintf('%s,%d', fn, j);
        end
        inputs{2,1} = fnames;
        
        % 運動パラメータファイル
        rpf = fullfile(subjDir, ['rp_ax' dataId{i} '.txt']);
        inputs{3,1} = cellstr(rpf);
        
        % バッチジョブの実行
        try
            spm_jobman('serial', jobs, '', inputs{:});
            fprintf('    GLM解析完了: %s\n', dn);
        catch
            fprintf('    エラー: ln_GLM_jobの実行に失敗: %s\n', fn);
        end
    end
    fprintf('ステップ6完了\n\n');
    
    fprintf('患者 %d/%d の処理が完了しました。\n', ctr, numSubj);
end


%% セクション4: 終了処理
% ==========================================================================
toc;  % 処理時間表示

fprintf('\n\n');
fprintf('==========================================================\n');
fprintf('  全ての処理が完了しました！\n');
fprintf('  処理患者数: %d 名\n', numSubj);
fprintf('==========================================================\n');