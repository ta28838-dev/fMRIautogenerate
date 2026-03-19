

% script to preprocess task and resting state data for BT patient study
%
% Dec. 7, 2015

% read text file containing list of directories
tfn = 'C:\Users\Tomotaka Ishizaki\Documents\MATLAB\subjectlist.txt';
dlist = abk_readtxt(tfn);
numSubj = length(dlist);

dataId = {
    'resting'
    'news'
    'picture'
 %  'ppt'
    'reading'
    'sensory'
    'verb'
    'digit'
 %  'tapping'
};
numData = length(dataId);
offset = 5;


resDir = 'SPMres';  % SPM results directory
% icaDir = 'ICA';     % ICA output directory

str = mfilename('fullpath');
[scriptDir,~,~] = fileparts(str);

% get SPM location
str = which('spm');
if isempty(str)
    fprintf('SPM missing. Please add to Matlab''s path...\n');
    return;
end
[spmDir,~,~] = fileparts(str);
tpmFn{1,1} = fullfile(spmDir,'tpm','grey.nii');
tpmFn{2,1} = fullfile(spmDir,'tpm','white.nii');
tpmFn{3,1} = fullfile(spmDir,'tpm','csf.nii');

% check melodic
% icaCmdStr = 'melodic -i %s -a concat -o %s --report --tr=%f -d %d';
% numic = 30;

% clean up options
opt.CSF = 1;
opt.WM = 1;

% batch files
nrun = 1; % enter the number of runs here
spm('defaults', 'FMRI');
spm_get_defaults('cmdline',true);
spm_jobman('initcfg');

tic;
for ctr=1:numSubj
    % get subject directory
    subjDir = dlist{ctr};
    fprintf('\n\n----------\nProcessing %s\n',subjDir);
    
    % copy anat file
    fn = fullfile(subjDir,'anat.nii');
    afn = abk_addpref(fn,'r');
    if exist(fn,'file') ~= 2
        fprintf('Missing file %s\n',fn);
        continue;
    end
    copyfile(fn,afn);
    
    % copy relevant ROIs
    fn = fullfile(abk_config('roidir'),'noise_csf.nii');
    csf = fullfile(subjDir,'noise_csf.nii');
    if exist(fn,'file') ~= 2
        fprintf('Missing file %s\n',fn);
        break;
    end
    copyfile(fn,csf);

    fn = fullfile(abk_config('roidir'),'noise_wm.nii');
    wmf = fullfile(subjDir,'noise_wm.nii');
    if exist(fn,'file') ~= 2
        fprintf('Missing file %s\n',fn);
        break;
    end
    copyfile(fn,wmf);

    fn = fullfile(abk_config('roidir'),'noise_gs.nii');
    gsf = fullfile(subjDir,'noise_gs.nii');
    if exist(fn,'file') ~= 2
        fprintf('Missing file %s\n',fn);
        break;  
        
    end
    copyfile(fn,gsf);

    fn = fullfile(abk_config('roidir'),'brain_mask.nii');
    bmf = fullfile(subjDir,'brain_mask.nii');
    if exist(fn,'file') ~= 2
        fprintf('Missing file %s\n',fn);
        break;
    end
    copyfile(fn,bmf);
    
    numvol = zeros(numData,1);
    numslices = zeros(numData,1);
    TRval = zeros(numData,1);
    
    % slice-timing correction and realignment
    jobfile = {fullfile(scriptDir,'realign_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(7, nrun);
    for i=1:numData
        ifn = fullfile(subjDir,[dataId{i} '.nii']);    
        if exist(ifn,'file') ~= 2
            fprintf('Missing file %s\n',ifn);
            continue;
        end

        % read image header
        vol = spm_vol(ifn);
        nvol = length(vol);
        numvol(i) = nvol;
        
        tr = vol(1).private.timing.tspace;
        TRval(i) = tr;
        
        nslices = vol(1).dim(3);
        numslices(i) = nslices;
        
        
        % remove the first 5 volumes
        try
            abk_trim4D(ifn,offset);
        catch
            fprintf('Error running abk_xtract4D for %s\n',ifn);
            continue;
        end

        nv = nvol-offset;
        xfnames = cell(nv,1);
        for j=1:nv
            str = sprintf('x%s.nii,%d',dataId{i},j);
            xfnames{j,1} = fullfile(subjDir,str);
        end
        inputs{1,1} = xfnames;       
        inputs{2,1} = nslices;
        inputs{3,1} = tr;
        inputs{4,1} = tr-(tr/nslices);
        inputs{5,1} = 1:nslices;    % ascending
        inputs{6,1} = ceil(nslices/2.0);
        
        % run job
        try
            spm_jobman('serial', jobs, '', inputs{:});  
        catch
            fprintf('Error running realign_job for %s\n',fn);
        end
    end
    
    % re-slice mean resting
    fn = fullfile(subjDir,'meanaxresting.nii');
    rfn = abk_addpref(fn,'rs_');
    try
        abk_reslice(fn);
    catch        
        fprintf('Error running abk_reslice for %s\n',fn);
        continue;
    end
    
    % co-registration to re-sliced resting mean image and smoothing
    fprintf('\n\n-----------\nCo-registering to mean resting and reslicing...\n');
    jobfile = {fullfile(scriptDir,'coreg_smooth_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(3, nrun);
    inputs{1,1} = cellstr(rfn); % reference image
    for i=1:numData
        ifn = fullfile(subjDir,[dataId{i} '.nii']);
        mfn = abk_addpref(ifn,'meanax');
        inputs{2,1} = cellstr(mfn); % mean image
        
        fn = abk_addpref(ifn,'ax');
        if exist(fn,'file') ~= 2
            fprintf('Missing file %s\n',fn);
            continue;
        end
        
        nv = numvol(i) - offset;
        fnames = cell(nv,1);
        for j=1:nv
            fnames{j,1} = sprintf('%s,%d',fn,j);
        end
        inputs{3,1} = fnames;
                        
        % run job
        try
            spm_jobman('serial', jobs, '', inputs{:});        
        catch
            fprintf('Error running coreg_smooth_job for %s\n',fn);
        end
    end
    
    % process anatomical 
    fprintf('\n\n-----------\nProcessing anatomical file...\n');
    jobfile = {fullfile(scriptDir,'proc_anat_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(7, nrun);
    mfn = abk_addpref(afn,'m');
    inputs{1,1} = cellstr(rfn); % reference image
    inputs{2,1} = cellstr(afn); % copy of anat image
    inputs{3,1} = tpmFn;        % SPM tmp files
    
    fnames = cell(4,1);    % relevant ROIs
    fnames{1,1} = csf;
    fnames{2,1} = wmf;
    fnames{3,1} = gsf;
    fnames{4,1} = bmf;
    inputs{4,1} = fnames;
    
    inputs{5,1} = 1.5*spm_get_bbox(afn);    % bounding box
    inputs{6,1} = cellstr(rfn);         % image defining space
    fnames = abk_addpref(fnames,'w');   % after normalization
    fnames{5,1} = mfn;
    inputs{7,1} = fnames;

    % run job
    try
        spm_jobman('serial', jobs, '', inputs{:});        
    catch
        fprintf('Error running proc_anat_job for %s\n',fn);
        break;
    end
        
    % do cleanup
    fprintf('\n\n-----------\nCleaning up data...\n');
    opt.CSFfn = abk_addpref(csf,'rw');  % csf after norm and co-reg
    opt.WMfn = abk_addpref(wmf,'rw');   % wm after norm and co-reg
    opt.maskfn = abk_addpref(bmf,'rw'); % whole brain mask after norm, coreg
    for i=1:numData
        ifn = fullfile(subjDir,[dataId{i} '.nii']);
        infn = abk_addpref(ifn,'srax'); % data after co-reg, smoothing
        
        if exist(infn,'file') ~= 2
            fprintf('Missing file %s\n',infn);
            continue;
        end
        
        opt.rparam = fullfile(subjDir,['rp_ax' dataId{i} '.txt']);
        try
            abk_cleanup(infn,opt);
        catch
            fprintf('Error running abk_cleanup for %s\n',infn);
        end
        
    end
    
    % do GLM
    fprintf('\n\n-----------\nRunning GLM...\n');
    jobfile = {fullfile(scriptDir,'ln_GLM_job.m')};
    jobs = repmat(jobfile, 1, nrun);
    inputs = cell(3, nrun);    
    for i=2:numData
        
        ifn = fullfile(subjDir,[dataId{i} '.nii']);
        fn = abk_addpref(ifn,'srax');
        if exist(fn,'file') ~= 2
            fprintf('Missing file %s\n',fn);
            continue;
        end
        
        dn = fullfile(subjDir,resDir,dataId{i});
        abk_mkspmdir(dn);
        inputs{1,1} = cellstr(dn);
        
        nv = numvol(i) - offset;
        fnames = cell(nv,1);
        for j=1:nv
            fnames{j,1} = sprintf('%s,%d',fn,j);
        end
        inputs{2,1} = fnames;
        
        rpf = fullfile(subjDir,['rp_ax' dataId{i} '.txt']);
        inputs{3,1} = cellstr(rpf);
        
        % run job
        try
            spm_jobman('serial', jobs, '', inputs{:});        
        catch
            fprintf('Error running ln_GLM_job for %s\n',fn);
        end
    end
    
    % do ICA
%     fprintf('\n\n-----------\nRunning ICA...\n');
%     for i=1:numData
%         fprintf('...%s\n',dataId{i});
%                 
%         % check for input file
%         ifn = fullfile(subjDir,['srax' dataId{i} '_regressed_CSF_WM_MVMT.nii']);
%         if exist(ifn,'file') ~= 2
%             fprintf('Missing file %s\n',ifn);
%             continue;
%         end
% 
%         % create output directory
%         dn = fullfile(subjDir,icaDir,dataId{i});        
%         try
%             mkdir(dn);
%         catch
%             fprintf('Error creating %s\n',dn);
%             continue;
%         end
%                 
%         % get TR
%         str = sprintf(icaCmdStr,ifn,dn,TRval(i),numic);        
%         try
%             [sts,res] = system(str);
%         catch
%             fprintf('Error running melodic on %s\n',ifn);
%         end
%     end
end
toc;
