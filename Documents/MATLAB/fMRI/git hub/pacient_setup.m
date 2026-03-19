%% setup_patient_data.m
% タスクfMRIデータの自動セットアップスクリプト
% 
% 機能:
% 1. 患者フォルダ選択（GUI）
% 2. preproc/resultsフォルダ作成
% 3. DICOM→NIfTI変換（dcm2niix使用）
% 4. niiファイルのリネーム＆preprocへコピー
% 5. 処理ログ保存
%
% 使用方法:
%   setup_patient_data
%
% 初回実行時のみdcm2niix.exeの場所を指定する必要があります

%% 初期化
clear;
clc;
fprintf('=== タスクfMRIデータ自動セットアップ ===\n\n');

%% dcm2niixのパス設定
config_file = 'dcm2niix_config.mat';
dcm2niix_path = '';

% 設定ファイルの確認
if exist(config_file, 'file')
    load(config_file, 'dcm2niix_path');
    fprintf('保存済みのdcm2niixパスを使用: %s\n', dcm2niix_path);
    
    % パスが有効か確認
    if ~exist(dcm2niix_path, 'file')
        warning('保存されたパスが無効です。再設定します。');
        dcm2niix_path = '';
    end
end

% パスの自動検出または手動選択
if isempty(dcm2niix_path)
    fprintf('dcm2niix.exeを検索中...\n');
    
    % 候補パスリスト
      candidate_paths = {
        'C:\Program Files (x86)\MRIcroGL\Resources\dcm2niix.exe'  % 基本はここにあると思う
        'C:\Program Files\MRIcroGL\Resources\dcm2niix.exe'        % 64bit版も念のため
        'C:\Program Files\dcm2niix\dcm2niix.exe'
        'C:\Program Files (x86)\dcm2niix\dcm2niix.exe'
        'C:\dcm2niix\dcm2niix.exe'
        'C:\Tools\dcm2niix\dcm2niix.exe'
        fullfile(userpath, 'dcm2niix.exe')
    };
    
    % 自動検出
    for i = 1:length(candidate_paths)
        if exist(candidate_paths{i}, 'file')
            dcm2niix_path = candidate_paths{i};
            fprintf('dcm2niix.exeを自動検出: %s\n', dcm2niix_path);
            break;
        end
    end
    
    % 見つからなかったら手動選択
    if isempty(dcm2niix_path)
        fprintf('dcm2niix.exeが見つかりません。\n');
        fprintf('ファイル選択ダイアログでdcm2niix.exeを選択してください。\n\n');
        
        [filename, pathname] = uigetfile('*.exe', 'dcm2niix.exeを選択してください');
        
        if filename == 0
            error('dcm2niix.exeが選択されませんでした。処理を中止します。');
        end
        
        dcm2niix_path = fullfile(pathname, filename);
        fprintf('dcm2niix.exeを設定: %s\n', dcm2niix_path);
    end
    
    % パスを保存
    save(config_file, 'dcm2niix_path');
    fprintf('パス設定を保存しました。\n\n');
end

%% 患者フォルダの選択
fprintf('患者フォルダを選択してください...\n');
patient_folder = uigetdir('E:/fMRI', '患者フォルダを選択');

if patient_folder == 0
    error('患者フォルダが選択されませんでした。処理を中止します。');
end

fprintf('選択された患者フォルダ: %s\n\n', patient_folder);

%% フォルダ構造の作成
fprintf('--- フォルダ構造を作成中 ---\n');

preproc_folder = fullfile(patient_folder, 'preproc');
results_folder = fullfile(patient_folder, 'results');

if ~exist(preproc_folder, 'dir')
    mkdir(preproc_folder);
    fprintf('作成: %s\n', preproc_folder);
else
    fprintf('既存: %s\n', preproc_folder);
end

if ~exist(results_folder, 'dir')
    mkdir(results_folder);
    fprintf('作成: %s\n', results_folder);
else
    fprintf('既存: %s\n', results_folder);
end

fprintf('\n');

%% タスクとフォルダ名のマッピング
task_mapping = {
    't1_mpr',     'anat'      % T1構造画像
    'sensory',    'sensory'   % 感覚タスク
    'news',       'news'      % ニュース聴取
    'verb',       'verb'      % 動詞生成
    'digit',      'digit'     % 数字スパン
    'picture',    'picture'   % 絵画名称
    'reading',    'reading'   % 読解
    'resting',    'resting'   % 安静時
};

%% 処理ログの初期化
log_file = fullfile(results_folder, sprintf('setup_log_%s.txt', datestr(now, 'yyyymmdd_HHMMSS')));
log_fid = fopen(log_file, 'w');
fprintf(log_fid, 'タスクfMRIデータ自動セットアップログ\n');
fprintf(log_fid, '実行日時: %s\n', datestr(now));
fprintf(log_fid, '患者フォルダ: %s\n\n', patient_folder);

%% 各タスクの処理
fprintf('--- DICOM→NIfTI変換とファイル配置 ---\n\n');

processed_tasks = {};
skipped_tasks = {};

for i = 1:size(task_mapping, 1)
    keyword = task_mapping{i, 1};
    task_name = task_mapping{i, 2};
    
    fprintf('[%d/%d] %s (%s) を処理中...\n', i, size(task_mapping, 1), task_name, keyword);
    
    % フォルダ検索（部分一致）
    all_folders = dir(patient_folder);
    matching_folder = '';
    
    for j = 1:length(all_folders)
        if all_folders(j).isdir && ...
           ~strcmp(all_folders(j).name, '.') && ...
           ~strcmp(all_folders(j).name, '..') && ...
           contains(all_folders(j).name, keyword, 'IgnoreCase', true)
            matching_folder = all_folders(j).name;
            break;
        end
    end
    
    % フォルダが見つからない場合
    if isempty(matching_folder)
        fprintf('  → スキップ: フォルダが見つかりません\n\n');
        skipped_tasks{end+1} = sprintf('%s (フォルダなし)', task_name);
        fprintf(log_fid, '%s: スキップ（フォルダなし）\n', task_name);
        continue;
    end
    
    task_folder = fullfile(patient_folder, matching_folder);
    fprintf('  フォルダ: %s\n', matching_folder);
    
    % DICOMファイルの確認
    dcm_files = dir(fullfile(task_folder, '*.dcm'));
    
    if isempty(dcm_files)
        fprintf('  → スキップ: DICOMファイルが見つかりません\n\n');
        skipped_tasks{end+1} = sprintf('%s (DICOMなし)', task_name);
        fprintf(log_fid, '%s: スキップ（DICOMなし）\n', task_name);
        continue;
    end
    
    fprintf('  DICOMファイル数: %d\n', length(dcm_files));
    
    % DICOM→NIfTI変換
    fprintf('  DICOM→NIfTI変換を実行中...\n');
    cmd = sprintf('"%s" "%s"', dcm2niix_path, task_folder);
    [status, result] = system(cmd);
    
    if status ~= 0
        fprintf('  → 警告: 変換に失敗しました\n');
        fprintf('  エラー内容: %s\n\n', result);
        skipped_tasks{end+1} = sprintf('%s (変換失敗)', task_name);
        fprintf(log_fid, '%s: 変換失敗\n', task_name);
        continue;
    end
    
    % 変換後のNIfTIファイル検索
    nii_files = dir(fullfile(task_folder, '*.nii'));
    
    if isempty(nii_files)
        fprintf('  → 警告: NIfTIファイルが生成されませんでした\n\n');
        skipped_tasks{end+1} = sprintf('%s (niiなし)', task_name);
        fprintf(log_fid, '%s: NIfTIファイル生成されず\n', task_name);
        continue;
    end
    
    fprintf('  生成されたNIfTIファイル数: %d\n', length(nii_files));
    
    % T1の場合は"co"を含まないファイルを選択
    if strcmp(task_name, 'anat')
        selected_file = '';
        for k = 1:length(nii_files)
            if ~contains(nii_files(k).name, 'co', 'IgnoreCase', true)
                selected_file = nii_files(k).name;
                break;
            end
        end
        
        if isempty(selected_file)
            % "co"を含まないファイルがない場合は最初のファイルを使用
            selected_file = nii_files(1).name;
            fprintf('  → 注意: "co"を含まないファイルが見つかりません。最初のファイルを使用します\n');
        end
    else
        % その他のタスクは最初のファイルを使用
        selected_file = nii_files(1).name;
    end
    
    fprintf('  選択されたファイル: %s\n', selected_file);
    
    % preprocフォルダへコピー
    source_file = fullfile(task_folder, selected_file);
    dest_file = fullfile(preproc_folder, [task_name '.nii']);
    
    copyfile(source_file, dest_file);
    fprintf('  コピー完了: %s → preproc/%s.nii\n', selected_file, task_name);
    
    processed_tasks{end+1} = task_name;
    fprintf(log_fid, '%s: 成功 (元ファイル: %s)\n', task_name, selected_file);
    
    fprintf('  ✓ 完了\n\n');
end

%% 処理結果のサマリー
fprintf('=== 処理完了 ===\n\n');
fprintf('処理成功: %d タスク\n', length(processed_tasks));
if ~isempty(processed_tasks)
    for i = 1:length(processed_tasks)
        fprintf('  - %s\n', processed_tasks{i});
    end
end

fprintf('\n');

fprintf('スキップ: %d タスク\n', length(skipped_tasks));
if ~isempty(skipped_tasks)
    for i = 1:length(skipped_tasks)
        fprintf('  - %s\n', skipped_tasks{i});
    end
end

fprintf('\n');

% ログファイルに結果を記録
fprintf(log_fid, '\n=== 処理結果 ===\n');
fprintf(log_fid, '処理成功: %d タスク\n', length(processed_tasks));
fprintf(log_fid, 'スキップ: %d タスク\n', length(skipped_tasks));
fclose(log_fid);

fprintf('処理ログ: %s\n\n', log_file);

% preprocフォルダを開く
fprintf('preprocフォルダを開きますか？ (y/n): ');
user_input = input('', 's');
if strcmpi(user_input, 'y')
    winopen(preproc_folder);
end

fprintf('\n次のステップ: 手順書の手順6（MATLAB起動、SPM8設定）から続行してください。\n');
fprintf('完了！\n');