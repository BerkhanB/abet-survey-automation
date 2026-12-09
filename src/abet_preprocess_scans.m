function manifest = abet_preprocess_scans(scans, termDir, availableCourses, version, overrides)
% Classify scan batches and keep references to the original TIFFs.
if nargin < 5
    overrides = abet_load_overrides(termDir);
end
folders = string({scans.folder})';
filenames = string({scans.name})';
[~, batches] = fileparts(folders);
manifest = table(batches, fullfile("raw", batches, filenames), strings(numel(scans), 1), ...
    'VariableNames', {'Batch', 'Source', 'Course'});
manifest = sortrows(manifest, {'Batch', 'Source'});
manifest.Status = strings(height(manifest), 1);
manifest.Staged = fullfile("..", "..", manifest.Source);
manifest.Report = strings(height(manifest), 1);
manifest.Detail = strings(height(manifest), 1);
manifest.TemplateVersion = repmat(version, height(manifest), 1);

batches = unique(manifest.Batch);
for k = 1:numel(batches)
    batch = batches(k);
    rows = find(manifest.Batch == batch);
    overrideRow = find(strcmpi(batch, overrides.Batch), 1);
    if isempty(overrideRow)
        [course, detail] = identifyCourse(fullfile(termDir, manifest.Source(rows)), availableCourses);
        status = "Sorted";
        if course == ""
            status = "Review";
        end
    else
        course = overrides.Course(overrideRow);
        if ismember(course, availableCourses)
            status = "Sorted";
            detail = "Course override";
        else
            status = "Review";
            detail = "No legacy template for " + course + ".";
        end
    end

    if status == "Review"
        route = "Review";
    else
        route = course;
    end
    manifest.Course(rows) = course;
    manifest.Status(rows) = status;
    manifest.Detail(rows) = detail;
    fprintf('%s (%d scans) -> %s\n', batch, numel(rows), route);
end
end

function [course, detail] = identifyCourse(paths, availableCourses)
% Look for three agreeing pages. Send any conflicting batch to review.
course = "";
observed = "";
votes = 0;
for k = 1:numel(paths)
    try
        [img, colorMap] = imread(paths(k));
        if ~isempty(colorMap)
            if islogical(img)
                img = uint8(img);
            end
            img = ind2gray(img, colorMap);
        elseif size(img, 3) >= 3
            img = rgb2gray(img(:, :, 1:3));
        end
    catch exception
        fprintf('Could not read %s. %s\n', paths(k), exception.message);
        continue;
    end
    quarter = max(1, round(size(img, 1) * 0.25));
    codes = headerCourseCodes(img(1:quarter, :));
    if isempty(codes)
        codes = headerCourseCodes(rot90(img(end-quarter+1:end, :), 2));
    end
    if isempty(codes)
        continue;
    end
    if numel(codes) > 1 || (observed ~= "" && codes(1) ~= observed)
        distinctCodes = unique([observed; codes(:)]);
        detail = "Conflicting course codes (" + strjoin(distinctCodes(distinctCodes ~= ""), ", ") + ").";
        return;
    end
    observed = codes(1);
    votes = votes + 1;
end

if votes < 3
    detail = sprintf('OCR confirmed %d scans. Three agreeing scans are required.', votes);
elseif ~ismember(observed, availableCourses)
    detail = "OCR identified " + observed + ", which needs a course mapping and template.";
else
    course = observed;
    detail = sprintf('OCR confirmed %d scans.', votes);
end
end

function codes = headerCourseCodes(header)
if ~islogical(header)
    header = imbinarize(imadjust(header));
end
result = ocr(header);
matches = regexpi(result.Text, '(?<![A-Z0-9])ME[ \t]*\d{3}(?![A-Z0-9])', 'match');
codes = unique(upper(regexprep(string(matches), '\s+', '')));
end
