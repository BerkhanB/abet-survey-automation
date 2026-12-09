function manifest = abet_extract_reports(manifest, runDir, templateDir, version, mapping, debugMode)
% Adapted from 2026_Spring/ABET_v2026.m by Berkhan Bayraktar.
courses = unique(manifest.Course(manifest.Status == "Sorted"));
for k = 1:numel(courses)
    course = courses(k);
    rows = find(manifest.Status == "Sorted" & manifest.Course == course);
    paths = cellstr(fullfile(runDir, manifest.Staged(rows)));
    templatePath = fullfile(templateDir, "ABET_" + course + "_" + version + ".jpg");
    report = fullfile("reports", "ABET_" + course + ".xlsx");
    debugFolder = fullfile(runDir, "debug", course);
    courseMapping = mapping(mapping.Course == str2double(extractAfter(course, "ME")), :);

    fprintf('\nProcessing %s (%d scans).\n', course, numel(rows));
    try
        [valid, failures] = extractCourse(paths, templatePath, fullfile(runDir, report), ...
            debugFolder, courseMapping, debugMode);
        manifest.Status(rows(valid)) = "Reported";
        manifest.Report(rows(valid)) = report;
        manifest.Status(rows(~valid)) = "ExtractionFailed";
        manifest.Detail(rows(~valid)) = manifest.Detail(rows(~valid)) + " | " + failures(~valid);
    catch exception
        warning('ABET:CourseFailed', '%s failed. %s', course, exception.message);
        manifest.Status(rows) = "ExtractionFailed";
        manifest.Detail(rows) = manifest.Detail(rows) + " | " + string(exception.message);
    end
end
end

function [valid, failures] = extractCourse(file_paths, base_img_path, reportPath, debug_folder, courseMapping, debug_mode)
% Adaptive Threshold Configuration
use_adaptive_threshold = true; % If true, blank rows are found from each row's contrast against the course's own noise level
contrast_k = 9; % A row counts as answered when its contrast exceeds contrast_k x noise sigma (lower = accept lighter marks, higher = stricter)
min_threshold = 0.0; % Optional minimum floor for the contrast threshold (set to 0 for no floor)
answer_threshold = 0.021; % Fixed raw-value threshold used only if adaptive thresholding is disabled
max_empty_answers = 4; % If a paper has MORE than this many empty question rows, all its answers (attendance included) are treated as empty (Inf = off)

% Alignment Configuration
align_max_distance = 12.0; % RANSAC inlier distance in pixels
align_attempts = 4; % RANSAC fits per transform model (fixed seeds, best fit kept); more = steadier, slightly slower

% Speed Configuration
align_scale = 1.0; % Image scale used for ORB feature detection (1.0 = full resolution; 0.5 is ~3-4x faster detection, verify alignment in debug images)
crop_top = 230;    % Rows above this are discarded after alignment (header area)
crop_left = 800;   % Columns left of this are discarded after alignment (question text area)


% Load and preprocess the template and compute its features once.
img_base_full = imread(base_img_path);
img_base_full = imgaussfilt(double(im2gray(img_base_full)), 2) / 255 > 0.78;
[baseFeatures, baseLocations] = computeBaseFeatures(img_base_full, align_scale);

% Output grid of the warp = cropped region of the base image only (same result as warp-then-crop,
% but the pixels that would be thrown away are never computed)
[base_h, base_w] = size(img_base_full);
outRef = imref2d([base_h - crop_top + 1, base_w - crop_left + 1], ...
    [crop_left - 0.5, base_w + 0.5], [crop_top - 0.5, base_h + 0.5]);
img_base = img_base_full(crop_top:end, crop_left:end);

% Sample of the template's printed (black) pixels, in full-image coordinates. Used to score how
% well a scan lines up with the template: student marks only add ink, so a well-aligned scan has
% ink on almost all of these points.
[ink_r, ink_c] = find(~img_base);
ink_step = max(1, floor(numel(ink_r) / 20000));
inkPoints = [ink_c(1:ink_step:end) + crop_left - 1, ink_r(1:ink_step:end) + crop_top - 1];

%% ANSWER POSITIONS
if debug_mode

    if ~exist(debug_folder, 'dir'), mkdir(debug_folder); end
    debug_filepath = fullfile(debug_folder, 'base_image_detection.png');
    [x_ans, y_ans, rect_size] = getAnswerPosition(img_base, debug_mode, debug_filepath);
else
    [x_ans, y_ans, rect_size] = getAnswerPosition(img_base);
end

numRows = size(y_ans, 1); % Number of answers per image
numCols = numel(file_paths);
expectedRows = courseMapping.CLO + strlength(courseMapping.SO) + 1;
if numRows ~= expectedRows
    error('ABET:TemplateRows', 'The template has %d answer rows. The mapping expects %d.', numRows, expectedRows);
end
failures = strings(numCols, 1);
allRawValues = cell(numCols, 1); % Store raw box values for all images
allResults = zeros(numRows, numCols); % Initialize with zeros

% Only the aligned images used for debug samples are kept (avoids moving every image back from the workers)
keep_aligned = false(numCols, 1);
if debug_mode
    num_samples = min(100, numCols);
    sample_indices = round(linspace(1, numCols, num_samples));
    keep_aligned(sample_indices) = true;
end
alignedImages = cell(numCols, 1);
alignScores = nan(numCols, 1);


%% LOAD + ALIGN + EXTRACT (single parallel pass, one image per iteration)
disp('Loading, aligning and extracting raw box values...');

parfor i = 1:numCols

    try
        img = loadScan(file_paths{i});
        [aligned, alignScores(i)] = correctImage(img, baseFeatures, baseLocations, outRef, ...
            align_scale, inkPoints, align_max_distance, align_attempts, i);
        diffImage = img_base & ~aligned;
        allRawValues{i} = extractRawValues(diffImage, x_ans, y_ans, rect_size);
        if keep_aligned(i)
            alignedImages{i} = aligned;
        end
    catch ME
        failures(i) = string(ME.message);
        allRawValues{i} = nan(numRows, length(x_ans));
    end
end


% Report the worst-aligned scans (low score = template lines don't match, check these debug images)
[sortedScores, scoreOrder] = sort(alignScores);
nShow = min(5, sum(~isnan(sortedScores)));
fprintf('Lowest alignment scores:');
fprintf(' img %d = %.2f;', [scoreOrder(1:nShow)'; sortedScores(1:nShow)']);
fprintf('\n');

hasValues = ~cellfun(@(v) isempty(v) || all(isnan(v), 'all'), allRawValues);
valid = find(hasValues)';
failures(~hasValues & failures == "") = "No response values could be read.";
allResults(:) = NaN;
allContrast = nan(numRows, numCols);
global_noise = NaN;
global_threshold = answer_threshold;
used_adaptive = false;
if ~isempty(valid)
    V = cat(3, allRawValues{valid}); % rows x boxes x images
    numBoxes = size(V, 2);

    % Step 2: Background level of every box position (question row x column). Each position has
    % its own unmarked level (printed digits, box borders), estimated as the median of that
    % position over all images where it is NOT the darkest box of its row.
    [~, rawMax] = max(V, [], 2);
    Vbg = V;
    Vbg((1:numBoxes) == rawMax) = NaN;
    box_baseline = median(Vbg, 3, 'omitnan');
    for r = 1:size(box_baseline, 1)
        nanCols = isnan(box_baseline(r, :));
        if any(nanCols)
            box_baseline(r, nanCols) = median(box_baseline(r, :), 'omitnan');
        end
    end
    if any(isnan(box_baseline), 'all')
        overall_base = median(box_baseline(:), 'omitnan');
        if isnan(overall_base)
            overall_base = 0;
        end
        box_baseline(isnan(box_baseline)) = overall_base;
    end

    % Step 3: Row contrast = darkest box above its own background, minus the median of the other
    % boxes of the same row above theirs. Using the row's own other boxes cancels page-level
    % shading (darker scans, gradients down the page), so light marks still stand out while a
    % blank row stays near zero. The noise scale is the robust spread (MAD) of the unmarked boxes.
    C = V - box_baseline;
    [cmax, ansIdx] = max(C, [], 2);
    Cother = C;
    Cother((1:numBoxes) == ansIdx) = NaN;
    otherMed = median(Cother, 2, 'omitnan');
    contrast = reshape(cmax - otherMed, numRows, []);
    ansIdx = reshape(ansIdx, numRows, []);
    q_rows = 1:max(1, numRows - 1); % attendance row left out of the noise estimate
    resid = Cother(q_rows, :, :) - otherMed(q_rows, :, :);
    resid = abs(resid(~isnan(resid)));
    global_noise = 1.4826 * median(resid);

    % Step 4: A row is answered when its contrast clears the threshold; the answer is the box that
    % stands out most above its own background
    used_adaptive = use_adaptive_threshold && global_noise > 0;
    if used_adaptive
        global_threshold = max(contrast_k * global_noise, min_threshold);
        ansIdx(contrast < global_threshold) = NaN;
        fprintf('Noise sigma: %.4f | Contrast threshold: %.4f | Blank question rows: %d of %d\n', ...
            global_noise, global_threshold, sum(isnan(ansIdx(q_rows, :)), 'all'), numel(ansIdx(q_rows, :)));
    else
        [rawVal, ansIdx] = max(V, [], 2);
        ansIdx = reshape(ansIdx, numRows, []);
        ansIdx(reshape(rawVal, numRows, []) < answer_threshold) = NaN;
        fprintf('Using fixed raw-value threshold: %.4f\n', answer_threshold);
    end
    allResults(:, valid) = ansIdx;
    allContrast(:, valid) = contrast;
end

% Step 5: A paper with too many empty question rows is treated as an empty paper (applied before
% both the debug output and the Excel export, so they always agree)
num_questions = max(1, numRows - 1);
effective_max_empty = min(max_empty_answers, num_questions - 1);
num_empty = sum(isnan(allResults(1:num_questions, :)), 1);
empty_papers = find(hasValues(:)' & num_empty > effective_max_empty);
allResults(:, empty_papers) = NaN;
fprintf('Papers treated as empty (more than %g empty answers): %d', effective_max_empty, numel(empty_papers));
if ~isempty(empty_papers)
    fprintf(' -> images %s', strjoin(string(empty_papers), ', '));
end
fprintf('\n');

if debug_mode

    if ~exist(debug_folder, 'dir'), mkdir(debug_folder); end
    
    % 1. Export raw box values to CSV in debug folder
    disp('Exporting raw box values to CSV in debug folder...');
    totalEntries = numCols * numRows;
    ImageIndex = zeros(totalEntries, 1);
    FileName = strings(totalEntries, 1);
    Question = strings(totalEntries, 1);
    Box1 = zeros(totalEntries, 1);
    Box2 = zeros(totalEntries, 1);
    Box3 = zeros(totalEntries, 1);
    Box4 = zeros(totalEntries, 1);
    MaxVal = zeros(totalEntries, 1);
    Contrast = zeros(totalEntries, 1);
    AlignScore = zeros(totalEntries, 1);
    EmptyAnswers = zeros(totalEntries, 1);
    EmptyPaper = false(totalEntries, 1);
    Global_Noise = repmat(round(global_noise, 4), totalEntries, 1);
    Global_Threshold = repmat(round(global_threshold, 4), totalEntries, 1);
    Answer = zeros(totalEntries, 1);
    
    entry_idx = 1;
    for img_idx = 1:numCols
        [~, name, extension] = fileparts(file_paths{img_idx});
        fname = string(name) + extension;
        raw_vals_i = allRawValues{img_idx};
        
        for row_idx = 1:numRows
            ImageIndex(entry_idx) = img_idx;
            FileName(entry_idx) = fname;
            if row_idx == numRows
                Question(entry_idx) = "Attendance";
            else
                Question(entry_idx) = sprintf("Q%d", row_idx);
            end
            
            if ~isempty(raw_vals_i) && size(raw_vals_i, 1) >= row_idx && size(raw_vals_i, 2) >= 4
                Box1(entry_idx) = round(raw_vals_i(row_idx, 1), 4);
                Box2(entry_idx) = round(raw_vals_i(row_idx, 2), 4);
                Box3(entry_idx) = round(raw_vals_i(row_idx, 3), 4);
                Box4(entry_idx) = round(raw_vals_i(row_idx, 4), 4);
                MaxVal(entry_idx) = round(max(raw_vals_i(row_idx, 1:4)), 4);
            else
                Box1(entry_idx) = NaN;
                Box2(entry_idx) = NaN;
                Box3(entry_idx) = NaN;
                Box4(entry_idx) = NaN;
                MaxVal(entry_idx) = NaN;
            end
            
            Contrast(entry_idx) = round(allContrast(row_idx, img_idx), 4);
            AlignScore(entry_idx) = round(alignScores(img_idx), 3);
            EmptyAnswers(entry_idx) = num_empty(img_idx);
            EmptyPaper(entry_idx) = ismember(img_idx, empty_papers);
            Answer(entry_idx) = allResults(row_idx, img_idx);
            entry_idx = entry_idx + 1;
        end
    end
    
    rawTable = table(ImageIndex, FileName, Question, Box1, Box2, Box3, Box4, MaxVal, Contrast, AlignScore, Global_Noise, Global_Threshold, EmptyAnswers, EmptyPaper, Answer);
    csv_filename = fullfile(debug_folder, 'raw_box_values.csv');
    writetable(rawTable, csv_filename);
    fprintf('Saved raw box values CSV to: %s\n', csv_filename);
    
    % 2. Generate debug sample images with compact box labels and bottom noise banner
    fprintf('Generating %d debug samples for answer extraction...\n', num_samples);

    % Slice the data per sample so each parallel worker only receives what it needs
    sampImgs = alignedImages(sample_indices);
    sampRaw = allRawValues(sample_indices);
    sampRes = allResults(:, sample_indices);
    sampNotes = strings(num_samples, 1);
    for idx = 1:num_samples
        if ismember(sample_indices(idx), empty_papers)
            sampNotes(idx) = sprintf('EMPTY PAPER: %d of %d answers empty, all answers ignored', ...
                num_empty(sample_indices(idx)), max(1, numRows - 1));
        end
    end

    % Draw directly into the image array (no figures) and write the PNGs in parallel
    parfor idx = 1:num_samples
        sampleIdx = sample_indices(idx);
        writeDebugSample(sampImgs{idx}, sampRaw{idx}, sampRes(:, idx), x_ans, y_ans, rect_size, ...
            global_noise, global_threshold, used_adaptive, sampNotes(idx), ...
            fullfile(debug_folder, sprintf('sample_extraction_%d.png', sampleIdx)));
        fprintf('Debug image number %d is saved.\n', sampleIdx)
    end
end


if any(hasValues)
    exportABETResults(allResults, courseMapping, reportPath);
end
valid = hasValues;
end

function img = loadScan(file_path)
% loadScan reads one scanned form and binarizes it (single precision is faster than double here)
[img, colorMap] = imread(file_path);
if ~isempty(colorMap)
    if islogical(img)
        img = uint8(img);
    end
    img = ind2gray(img, colorMap);
elseif size(img, 3) >= 3
    img = rgb2gray(img(:, :, 1:3));
end
img = imgaussfilt(im2single(img), 2) > 0.85;
end

function [features, locations] = detectFeatures(img, scale)
% detectFeatures detects ORB features (faster than SURF), optionally on a downscaled copy, and
% returns their locations in FULL-resolution pixel coordinates.
if scale < 1
    img = imresize(img, scale);
end
points = detectORBFeatures(img);
points = selectStrongest(points, 2000); % Limit for speed
[features, points] = extractFeatures(img, points);
locations = double(points.Location);
if scale < 1
    locations = (locations - 0.5) / scale + 0.5; % Map back to full-resolution pixel centers
end
end

function [baseFeatures, baseLocations] = computeBaseFeatures(img_base, scale)
% computeBaseFeatures computes the base template features once per course
[baseFeatures, baseLocations] = detectFeatures(img_base, scale);
end

function [alignedImage, bestScore] = correctImage(image, baseFeatures, baseLocations, outRef, scale, inkPoints, maxDistance, attempts, seed)
% Detect features in the current image
[currFeatures, currLocations] = detectFeatures(image, scale);
if size(currLocations, 1) < 3 || currFeatures.NumFeatures == 0
    error('No ORB features detected on scan.');
end

% Match features between the current image and the base image
indexPairs = matchFeatures(currFeatures, baseFeatures);
if size(indexPairs, 1) < 3
    error('No transformation could be estimated from the matched features.');
end

% Retrieve the matched point locations
matchedCurrPoints = currLocations(indexPairs(:, 1), :);
matchedBasePoints = baseLocations(indexPairs(:, 2), :);

% Find unique matches
[uniqueMatchedBasePoints, uniqueIdx] = unique(matchedBasePoints, 'rows');
uniqueMatchedCurrPoints = matchedCurrPoints(uniqueIdx, :);

% Estimate the transformation using RANSAC. Affine can absorb shear from bad matches (e.g. when a
% student shades a whole column), while similarity (rotation + scale + shift) cannot, which fits a
% flatbed scan. Both are tried and the one whose result best overlaps the template's printed lines wins.
% RANSAC is random, so a single fit can land on a wrong solution and the same scan can give a
% different answer on the next run. Each model is fitted several times with fixed seeds (the same
% result on every run) and the best-scoring fit is kept.
bestScore = -Inf;
tform = [];
for attempt = 1:attempts
    for model = ["affine", "similarity"]
        try
            rng(seed * 100 + attempt, 'twister');
            [tf, ~] = estgeotform2d(uniqueMatchedCurrPoints, uniqueMatchedBasePoints, model, ...
                'MaxDistance', maxDistance, 'MaxNumTrials', 3000, 'Confidence', 99.9);
            A = tf.A(1:2, 1:2);
            sv = svd(A);
            if det(A) <= 0 || sv(2) < 0.4 || sv(1) > 2.5 || sv(1) / sv(2) > 1.25
                continue
            end
            s = alignmentScore(image, tf, inkPoints);
            if s > bestScore
                bestScore = s;
                tform = tf;
            end
        catch
            % Not enough matches for this model; try the next one
        end
    end
end
if isempty(tform)
    error('No transformation could be estimated from the matched features.');
end

% Apply the transformation, computing only the cropped region of the base image
alignedImage = imwarp(image, tform, 'OutputView', outRef, 'FillValues', 1);
end

function score = alignmentScore(image, tform, inkPoints)
% alignmentScore returns the share of the template's printed pixels that land on ink in the scan
% (1 = perfect overlap). Only the sampled points are mapped, so no image is warped here.
p = round(transformPointsInverse(tform, inkPoints));
[h, w] = size(image);
inside = p(:, 1) >= 1 & p(:, 1) <= w & p(:, 2) >= 1 & p(:, 2) <= h;
idx = sub2ind([h, w], p(inside, 2), p(inside, 1));
score = sum(~image(idx)) / size(inkPoints, 1);
end

function [x_ans, y_ans, rect_size] = getAnswerPosition(img, debug_mode, debug_filepath)
% getAnswerPosition Detects circles in the given image and calculates
% the positions and sizes of answer boxes based on detected features.
%
% Inputs:
%   img - The input image containing circles and other features.
%   debug_mode - Boolean to enable debug visualizations (optional).
%   debug_filepath - Path to save debug image (optional).
%
% Outputs:
%   x_ans - x-coordinates of the answer box centers.
%   y_ans - y-coordinates of the answer box centers.
%   rect_size - Size of the answer boxes [width, height].

if nargin < 2
    debug_mode = false;
    debug_filepath = '';
end

% Step 1: Detect circles in the image
[centers, radii, metric] = imfindcircles(img, [6 40], 'ObjectPolarity', 'dark', 'Sensitivity', 0.8);

% Filter circles based on a strong metric value
selection = metric > 0.7;
centersStrong = centers(selection, :);
radiiStrong = radii(selection);
if size(centersStrong, 1) < 5
    error('ABET:TemplateCircles', 'Expected at least 5 dark circles in template, found %d.', size(centersStrong, 1));
end

% Step 2: Sort circles by y-axis (ascending order)
[~, sortYIdx] = sort(centersStrong(:, 2));
centersSorted = centersStrong(sortYIdx, :);
radiiSorted = radiiStrong(sortYIdx);

% Step 3: Sort the first two rows by x-axis
% Sorting the first four circles: top left, top right, second row left, second row right
[~, firstRowIdx] = sort(centersSorted(1:2, 1));
centersSorted(1:2, :) = centersSorted(firstRowIdx, :);
radiiSorted(1:2) = radiiSorted(firstRowIdx);

[~, secondRowIdx] = sort(centersSorted(3:4, 1));
centersSorted(3:4, :) = centersSorted(secondRowIdx + 2, :);
radiiSorted(3:4) = radiiSorted(secondRowIdx + 2);

% Define tolerance for calculations
h_tolerance = 0.3;
w_tolerance = 0.4;
w_dot_excel = 3.71; % Excel cell width for the dot
w_ans_excel = 4.57; % Excel cell width for the answers
num_answers = 4;

% Calculate widths based on Excel and image measurements
w_total_excel = w_dot_excel + w_ans_excel * num_answers;
w_total_jpg = centersSorted(2, 1) - centersSorted(1, 1);
w_dot_jpg = w_dot_excel * w_total_jpg / w_total_excel;
w_ans_jpg = w_ans_excel * w_total_jpg / w_total_excel;

% Calculate the height and width of the answer box
box_height = round(min([min(diff(centersSorted(5:end, 2))) * (1 - h_tolerance), ...
    0.4 * (centersSorted(3, 2) - centersSorted(1, 2))]), 0);
box_width = round((w_total_jpg) * w_ans_excel / w_total_excel * (1 - w_tolerance), 0);
rect_size = [box_width, box_height];

% Determine y-coordinates for the answer boxes
y_ans = round(centersSorted(5:end, 2), 0);

% Determine x-coordinates for the answer boxes
x_base = centersSorted(1, 1);
x_ans = zeros(4, 1);
for i = 1:4
    x_ans(i) = x_base + (w_dot_jpg + w_ans_jpg) / 2 + w_ans_jpg * (i - 1);
end


if debug_mode
    % Visualization
    fig = figure('Visible', 'off');
    imshow(img); hold on;
    viscircles(centersSorted, radiiSorted, 'EdgeColor', 'b');
    title('Detected Circles and Answer Box Positions');

    % Number the circles for debugging purposes
    for i = 1:size(centersSorted, 1)
        text(centersSorted(i, 1) + 30, centersSorted(i, 2), num2str(i), ...
            'Color', 'red', 'FontSize', 12, 'FontWeight', 'bold', ...
            'HorizontalAlignment', 'center');
    end
    for j = 1:size(y_ans, 1)
        for i = 1:4
            rectangle('Position', [x_ans(i) - box_width / 2, y_ans(j) - box_height / 2, box_width, box_height], ...
                'EdgeColor', 'r', 'LineWidth', 2);
            viscircles([x_ans(i), y_ans(j)], 10, 'EdgeColor', 'b');
        end
    end

    hold off;
    if ~isempty(debug_filepath)
        saveas(fig, debug_filepath);
    end
    close(fig);
end

% Draw rectangles for answer boxes and visualize positions

end

function raw_values = extractRawValues(image, x_ans, y_ans, rect_size)
% extractRawValues extracts raw mean intensity values for each answer box.
[imgH, imgW] = size(image);
box_width = rect_size(1);
box_height = rect_size(2);
x_ans_left = round(x_ans - box_width / 2, 0);
y_ans_top = round(y_ans - box_height / 2, 0);

raw_values = nan(length(y_ans_top), length(x_ans_left));
for j = 1:length(y_ans_top)
    y1 = max(1, y_ans_top(j));
    y2 = min(imgH, y_ans_top(j) + box_height - 1);
    if y1 > y2
        continue
    end
    for i = 1:length(x_ans_left)
        x1 = max(1, x_ans_left(i));
        x2 = min(imgW, x_ans_left(i) + box_width - 1);
        if x1 > x2
            continue
        end
        region = image(y1:y2, x1:x2);
        raw_values(j, i) = mean(region, 'all', 'omitnan');
    end
end
end

function exportABETResults(allResults, courseMapping, reportPath)
% Preserve the original ABET summary layout and scoring.
soValue = char(courseMapping.SO);
n_CLO = courseMapping.CLO;

% Transform allResults similar to previous resexcel calculation
allResults = [5 * ones(1, size(allResults, 1) - 1) - allResults(1:end-1, :)', allResults(end, :)'];

% Initialize ABET outcomes
ABET_outcomes = zeros(4, size(allResults, 2));
Mean = zeros(1, size(allResults, 2));
Student_Number = zeros(1, size(allResults, 2));

% Calculate ABET outcomes and summary statistics
for i = 1:size(ABET_outcomes, 2)
    for j = 1:size(ABET_outcomes, 1)
        ABET_outcomes(j, i) = sum(allResults(:, i) == j);
    end
    Student_Number(i) = sum(ABET_outcomes(:, i));
    if Student_Number(i) > 0
        Mean(i) = round(([1 2 3 4] * ABET_outcomes(:, i)) / Student_Number(i), 2);
    else
        Mean(i) = NaN; % No valid responses for this column
    end
end

% Convert outcomes to table
T = array2table(ABET_outcomes);
T(5, :) = num2cell(Mean);
T(6, :) = num2cell(Student_Number);

% Define the headers for the table
TableHeaders = strings(1, size(ABET_outcomes, 2));
for i = 1:n_CLO
    TableHeaders(i) = "CLO" + num2str(i);
end
for i = n_CLO + 1 : size(ABET_outcomes, 2) - 1
    TableHeaders(i) = "SO" + soValue(i-n_CLO);
end
TableHeaders(end) = "Attendance";

T.Properties.VariableNames = TableHeaders;

% Add state column to the table
State = {'1', '2', '3', '4', 'Average', 'TOTAL'}';
T = addvars(T, State, 'Before', 'CLO1');

writetable(T, reportPath, 'Sheet', 1, 'UseExcel', false);
fprintf('Saved results to %s\n', reportPath);
end

function writeDebugSample(img, raw_vals, res_row, x_ans, y_ans, rect_size, noise, thr, used_adaptive, note, outPath)
% writeDebugSample renders the extraction overlay straight into an RGB array and saves it as PNG.
% This avoids figure/axes creation, which dominates the runtime of saveas-based debug output.
if isempty(img)
    return;
end
box_width = rect_size(1);
box_height = rect_size(2);
x_left = round(x_ans - box_width / 2, 0);
y_top = round(y_ans - box_height / 2, 0);

rgb = repmat(uint8(img) * 255, [1 1 3]);
red = [255 0 0]; green = [0 255 0]; yellow = [255 255 0];

selRects = zeros(0, 4);
othRects = zeros(0, 4);
valStr = {}; valPos = zeros(0, 2); valCol = zeros(0, 3);
resStr = cell(numel(y_top), 1); resPos = zeros(numel(y_top), 2); resCol = zeros(numel(y_top), 3);

for j = 1:numel(y_top)
    ans_idx = res_row(j);
    for c = 1:numel(x_left)
        rect = [x_left(c), y_top(j), box_width, box_height];
        is_selected = ~isnan(ans_idx) && c == ans_idx;
        if is_selected
            selRects(end+1, :) = rect; %#ok<AGROW>
        else
            othRects(end+1, :) = rect; %#ok<AGROW>
        end
        if ~isempty(raw_vals) && size(raw_vals, 1) >= j && size(raw_vals, 2) >= c && ~isnan(raw_vals(j, c))
            valStr{end+1, 1} = regexprep(sprintf('%.3f', raw_vals(j, c)), '^0\.', '.'); %#ok<AGROW>
            valPos(end+1, :) = [x_left(c) + box_width / 2, y_top(j) + box_height + 1]; %#ok<AGROW>
            if is_selected
                valCol(end+1, :) = green; %#ok<AGROW>
            else
                valCol(end+1, :) = yellow; %#ok<AGROW>
            end
        end
    end

    if isnan(ans_idx)
        if ~isempty(raw_vals) && size(raw_vals, 1) >= j
            resStr{j} = sprintf('None (max: %.3f)', max(raw_vals(j, :)));
        else
            resStr{j} = 'None';
        end
        resCol(j, :) = red;
    else
        if ~isempty(raw_vals) && size(raw_vals, 1) >= j && ans_idx <= size(raw_vals, 2)
            resStr{j} = sprintf('Ans: %d (val: %.3f)', ans_idx, raw_vals(j, ans_idx));
        else
            resStr{j} = sprintf('Ans: %d', ans_idx);
        end
        resCol(j, :) = green;
    end
    resPos(j, :) = [x_left(end) + box_width + 15, y_top(j) + box_height / 2];
end

if ~isempty(othRects)
    rgb = insertShape(rgb, 'Rectangle', othRects, 'Color', red, 'LineWidth', 1);
end
if ~isempty(selRects)
    rgb = insertShape(rgb, 'Rectangle', selRects, 'Color', green, 'LineWidth', 2);
end
if ~isempty(valStr)
    rgb = insertText(rgb, valPos, valStr, 'FontSize', 9, 'TextColor', valCol, ...
        'BoxColor', 'black', 'BoxOpacity', 1, 'AnchorPoint', 'CenterTop');
end
rgb = insertText(rgb, resPos, resStr, 'FontSize', 10, 'TextColor', resCol, ...
    'BoxColor', 'black', 'BoxOpacity', 1, 'AnchorPoint', 'LeftCenter');

if used_adaptive
    banner = sprintf('Noise sigma: %.4f   |   Contrast threshold: %.4f', noise, thr);
else
    banner = sprintf('Fixed raw-value threshold: %.4f', thr);
end
rgb = insertText(rgb, [round(size(img, 2) / 2), size(img, 1) - 30], banner, 'FontSize', 14, ...
    'TextColor', 'white', 'BoxColor', 'black', 'BoxOpacity', 1, 'AnchorPoint', 'Center');
if strlength(note) > 0
    rgb = insertText(rgb, [round(size(img, 2) / 2), size(img, 1) - 65], char(note), 'FontSize', 14, ...
        'TextColor', red, 'BoxColor', 'black', 'BoxOpacity', 1, 'AnchorPoint', 'Center');
end

imwrite(rgb, outPath);
end

