function runDir = run_abet(term, options)
%RUN_ABET Sort ABET TIFF scans and generate one workbook per course.
%   run_abet("2026_Fall") processes batches and loose optical TIFFs in terms/2026_Fall/raw.
%   run_abet("2026_Fall", Debug=true) also writes alignment diagnostics.
arguments
    term (1,1) string
    options.TemplateVersion (1,1) string = "2023"
    options.Debug (1,1) logical = false
end

if ismissing(term) || isempty(regexp(term, '^\d{4}_(Spring|Summer|Fall|Winter)$', 'once'))
    error('ABET:InvalidTerm', 'Use a term such as 2026_Fall.');
end
version = options.TemplateVersion;
if ismissing(version) || isempty(regexp(version, '^\d{4}$', 'once'))
    error('ABET:InvalidTemplateVersion', 'Use the four-digit template version, such as 2023.');
end

root = fileparts(mfilename('fullpath'));
termDir = fullfile(root, 'terms', term);
rawDir = fullfile(termDir, 'raw');
runsDir = fullfile(termDir, 'runs');
if ~isfolder(rawDir)
    mkdir(rawDir);
end
if ~isfolder(runsDir)
    mkdir(runsDir);
end

scans = dir(fullfile(rawDir, '*', '*'));
isTiff = @(names) endsWith(names, [".tif", ".tiff"], 'IgnoreCase', true);
scans = scans(~[scans.isdir] & isTiff(string({scans.name})));
looseFiles = dir(rawDir);
looseScans = looseFiles(~[looseFiles.isdir] & isTiff(string({looseFiles.name})));
scans = [scans(:); looseScans(:)];
runDir = "";
if isempty(scans)
    fprintf('No TIFF scans found. Put optical TIFFs or course batch folders under %s.\n', rawDir);
    return;
end

templateDir = fullfile(root, 'templates', version);

% Use an absolute path so this entry point works from any MATLAB current folder.
sourceDir = fullfile(root, 'src');
pathEntries = string(strsplit(path, pathsep));
if ispc
    onPath = any(strcmpi(pathEntries, string(sourceDir)));
else
    onPath = any(strcmp(pathEntries, string(sourceDir)));
end
if ~onPath
    addpath(sourceDir);
    restorePath = onCleanup(@() rmpath(sourceDir)); %#ok<NASGU>
end

[~, token] = fileparts(tempname(runsDir));
startedAt = string(datetime('now', 'TimeZone', 'UTC', 'Format', 'yyyyMMdd''T''HHmmss''Z'''));
runDir = fullfile(runsDir, startedAt + "_" + token);
mkdir(runDir);
statusFile = fullfile(runDir, 'run_status.txt');
runInfo = ["Term=" + term; "TemplateVersion=" + version; "Debug=" + string(options.Debug)];
writelines(["Status=Running"; runInfo], statusFile);
fprintf('Run folder: %s\n', runDir);

try
    mkdir(fullfile(runDir, 'reports'));
    manifestPath = fullfile(runDir, 'manifest.csv');
    opticalDir = fullfile(root, 'templates', 'optical_v1');
    overrides = abet_load_overrides(termDir);
    [optical, legacyScans] = abet_process_optical_scans(scans, runDir, termDir, opticalDir, options.Debug, overrides);
    manifest = sortrows(optical, {'Batch', 'Source'});
    if ~isempty(legacyScans)
        mapping = loadLegacyMapping(fullfile(templateDir, 'course_mapping.csv'));
        courses = compose("ME%03.0f", mapping.Course);
        availableCourses = courses(isfile(fullfile(templateDir, "ABET_" + courses + "_" + version + ".jpg")));
        legacy = abet_preprocess_scans(legacyScans, termDir, availableCourses, version, overrides);
        partial = sortrows([legacy; optical], {'Batch', 'Source'});
        partial.Original = fullfile(termDir, partial.Source);
        writetable(partial, manifestPath, QuoteStrings='all');
        legacy = abet_extract_reports(legacy, runDir, templateDir, version, mapping, options.Debug);
        manifest = sortrows([legacy; optical], {'Batch', 'Source'});
    end
    manifest.Original = fullfile(termDir, manifest.Source);
    writetable(manifest, manifestPath, QuoteStrings='all');

    reported = nnz(manifest.Status == "Reported");
    review = nnz(manifest.Status == "Review");
    failed = nnz(manifest.Status == "ExtractionFailed");
    state = "Complete";
    if review + failed > 0
        state = "Needs review";
    end
    writelines(["Status=" + state; runInfo; "Reported=" + reported; ...
        "Review=" + review; "ExtractionFailed=" + failed], statusFile);
    fprintf('%d scans reported, %d for review, %d failed extraction.\n', reported, review, failed);
catch problem
    writelines(["Status=Failed"; runInfo; string(problem.message)], statusFile);
    rethrow(problem);
end
end

function mapping = loadLegacyMapping(mappingFile)
importOptions = detectImportOptions(mappingFile);
importOptions = setvartype(importOptions, {'Course', 'CLO'}, 'double');
importOptions = setvartype(importOptions, 'SO', 'string');
mapping = readtable(mappingFile, importOptions);
courses = compose("ME%03.0f", mapping.Course);
if isempty(courses) || numel(unique(courses)) ~= height(mapping) || ...
        any(isnan(mapping.Course) | mod(mapping.Course, 1) ~= 0 | mapping.Course < 100 | mapping.Course > 999) || ...
        any(isnan(mapping.CLO) | mod(mapping.CLO, 1) ~= 0 | mapping.CLO < 1) || ...
        any(ismissing(mapping.SO)) || any(cellfun(@isempty, regexp(cellstr(mapping.SO), '^[1-7]+$', 'once')))
    error('ABET:InvalidMapping', 'Check the course codes, CLO counts, and SO digits in %s.', mappingFile);
end
end
