function [manifest, legacyScans] = abet_process_optical_scans(scans, runDir, termDir, templateDir, debugMode, overrides)
% Read the circular forms. Unrecognized scans go to the legacy pipeline.
if nargin < 6
    overrides = abet_load_overrides(termDir);
end
maps = dir(fullfile(templateDir, '*_Survey.json'));
if ~isempty(maps)
    courseCodes = erase(string({maps.name}), "_Survey.json");
    reference = jsondecode(fileread(fullfile(maps(1).folder, maps(1).name)));
else
    courseCodes = strings(0, 1);
    reference = struct([]);
end
geometryCache = containers.Map('KeyType', 'char', 'ValueType', 'any');
nScans = numel(scans);
handled = false(size(scans));
responses = cell(nScans, 1);

mBatch = strings(nScans, 1);
mSource = strings(nScans, 1);
mCourse = strings(nScans, 1);
mStatus = strings(nScans, 1);
mStaged = strings(nScans, 1);
mReport = strings(nScans, 1);
mDetail = strings(nScans, 1);
mVersion = strings(nScans, 1);
nManifest = 0;

for k = 1:nScans
    input = fullfile(scans(k).folder, scans(k).name);
    loose = strcmpi(scans(k).folder, fullfile(termDir, 'raw'));
    recognized = false;
    usable = false(4, 1);
    readError = "";
    if ~isempty(maps) || loose
        try
            [image, colorMap] = imread(input);
            if ~isempty(colorMap)
                if islogical(image)
                    image = uint8(image);
                end
                image = ind2gray(image, colorMap);
            elseif size(image, 3) >= 3
                image = im2gray(image(:, :, 1:3));
            end
            image = im2uint8(image);
        catch problem
            readError = string(problem.message);
        end
        if readError == "" && ~isempty(maps)
            [corners, usable, recognized] = findCorners(image, reference);
        end
    end
    if ~recognized && ~loose && readError == ""
        continue
    end
    handled(k) = true;
    name = string(scans(k).name);
    if loose
        [~, batch] = fileparts(name);
        source = fullfile("raw", name);
    else
        [~, batch] = fileparts(string(scans(k).folder));
        source = fullfile("raw", batch, name);
    end
    course = "";
    status = "Review";
    version = "";
    if recognized
        version = "optical_v1";
        detail = "Optical orientation markers incomplete or ambiguous.";
    elseif readError ~= ""
        detail = "Could not read TIFF: " + readError;
    else
        detail = "Form could not be recognized from page markers. Put legacy scans in a course batch subfolder.";
    end
    if recognized && nnz(usable) >= 3
        try
            [upright, pxPerMm] = alignPage(image, corners, usable, reference);
            [course, detail] = identifyCourse(upright, pxPerMm, batch, overrides, courseCodes);
            if course ~= ""
                if ~isKey(geometryCache, char(course))
                    file = fullfile(templateDir, course + "_Survey.json");
                    geometryCache(char(course)) = jsondecode(fileread(file));
                end
                geometry = geometryCache(char(course));
                [response, detail, diag] = readResponses(upright, pxPerMm, geometry, usable);
                if debugMode
                    writeDiagnostics(runDir, batch, name, loose, upright, pxPerMm, geometry, diag);
                end
                if ~isempty(response)
                    status = "Sorted";
                    responses{k} = addvars(response, source, 'Before', 1, 'NewVariableNames', 'Source');
                end
            end
        catch problem
            status = "ExtractionFailed";
            detail = string(problem.message);
        end
    end
    nManifest = nManifest + 1;
    mBatch(nManifest) = batch;
    mSource(nManifest) = source;
    mCourse(nManifest) = course;
    mStatus(nManifest) = status;
    mStaged(nManifest) = fullfile("..", "..", source);
    mReport(nManifest) = "";
    mDetail(nManifest) = detail;
    mVersion(nManifest) = version;
end

manifest = table(mBatch(1:nManifest), mSource(1:nManifest), mCourse(1:nManifest), ...
    mStatus(1:nManifest), mStaged(1:nManifest), mReport(1:nManifest), ...
    mDetail(1:nManifest), mVersion(1:nManifest), ...
    'VariableNames', {'Batch','Source','Course','Status','Staged','Report','Detail','TemplateVersion'});

legacyScans = scans(~handled);
responses = responses(handled);
courses = unique(manifest.Course(manifest.Status == "Sorted"));
for k = 1:numel(courses)
    course = courses(k);
    rows = find(manifest.Course == course & manifest.Status == "Sorted");
    geometry = geometryCache(char(course));
    courseResponses = vertcat(responses{rows});
    if numel(geometry.programs) > 1
        progList = string(geometry.programs);
        for p = 1:numel(progList)
            prog = progList(p);
            progMask = courseResponses.Program == prog;
            if ~any(progMask)
                continue
            end
            progRows = rows(progMask);
            report = fullfile("reports", course + "_Optical_" + prog + ".xlsx");
            try
                writeProgramReport(vertcat(responses{progRows}), fullfile(runDir, report));
                manifest.Status(progRows) = "Reported";
                manifest.Report(progRows) = report;
                fprintf('%s (%s, %d optical scans) -> %s\n', course, prog, numel(progRows), report);
            catch problem
                manifest.Status(progRows) = "ExtractionFailed";
                manifest.Detail(progRows) = manifest.Detail(progRows) + " | " + string(problem.message);
                warning('ABET:OpticalReportFailed', '%s (%s): %s', course, prog, problem.message);
            end
        end
    else
        report = fullfile("reports", course + "_Optical.xlsx");
        try
            writeProgramReport(courseResponses, fullfile(runDir, report));
            manifest.Status(rows) = "Reported";
            manifest.Report(rows) = report;
            fprintf('%s (%d optical scans) -> %s\n', course, numel(rows), report);
        catch problem
            manifest.Status(rows) = "ExtractionFailed";
            manifest.Detail(rows) = manifest.Detail(rows) + " | " + string(problem.message);
            warning('ABET:OpticalReportFailed', '%s: %s', course, problem.message);
        end
    end
end
end

function [points, usable, recognized] = findCorners(image, reference)
% Search at the A4 scan scale, allowing for printer fit-to-page margins.
[h, w] = size(image);
ordered = reference.markers(markerOrder(reference));
pxPerMm = min(h, w) / reference.page_mm.width;
markerSize = ordered(1).size_mm * pxPerMm;
insetX = ordered(1).x_mm * pxPerMm;
insetY = ordered(1).y_mm * pxPerMm;
margin = round(38 * pxPerMm);
xs = [1, w - margin + 1, w - margin + 1, 1];
ys = [1, 1, h - margin + 1, h - margin + 1];
targets = [insetX, insetY; w - insetX, insetY; w - insetX, h - insetY; insetX, h - insetY];
detected = nan(4, 2);
observed = strings(1, 4);

for k = 1:4
    patch = image(ys(k):ys(k) + margin - 1, xs(k):xs(k) + margin - 1);
    hi = double(prctile(patch(:), 90));
    lo = double(min(patch(:)));
    if hi - lo < 35
        continue
    end
    thr = hi - 0.45 * (hi - lo);
    stats = regionprops(patch < thr, 'Area', 'BoundingBox', 'Solidity', 'ConvexHull');
    bestDistance = 28 * pxPerMm;
    for j = 1:numel(stats)
        if stats(j).Solidity < 0.86 || size(stats(j).ConvexHull, 1) < 3
            continue
        end
        [rotW, rotH, rotCenter] = orientedBoundingBox(stats(j).ConvexHull);
        if rotW <= 0 || rotH <= 0 || ...
                any([rotW, rotH] < 0.62 * markerSize | [rotW, rotH] > 1.48 * markerSize) || ...
                min(rotW, rotH) / max(rotW, rotH) < 0.72
            continue
        end
        rotExt = stats(j).Area / (rotW * rotH);
        if rotExt > 0.87
            shape = "square";
        elseif rotExt >= 0.68 && rotExt <= 0.87
            shape = "circle";
        elseif rotExt >= 0.40 && rotExt <= 0.63
            shape = "triangle";
        else
            continue
        end
        center = rotCenter + [xs(k), ys(k)] - 1;
        distance = norm(center - targets(k, :));
        if distance < bestDistance
            detected(k, :) = center;
            observed(k) = shape;
            bestDistance = distance;
        end
    end
end

expected = string({ordered.shape});
shifts = mod((0:3)' + (0:3), 4) + 1;
matches = observed(shifts) == expected;
counts = sum(matches, 2);
[best, orientation] = max(counts);
recognized = best >= 3 || (best == 2 && all(ismember(["circle","triangle"], observed)));
points = detected(shifts(orientation, :), :);
usable = matches(orientation, :)';
if best < 3 || nnz(counts == best) ~= 1
    usable(:) = false;
end
end

function [rotW, rotH, rotCenter] = orientedBoundingBox(hull)
bestArea = Inf;
rotW = 0;
rotH = 0;
rotCenter = [0, 0];
for i = 1:size(hull, 1) - 1
    edge = hull(i + 1, :) - hull(i, :);
    if all(edge == 0)
        continue
    end
    theta = atan2(edge(2), edge(1));
    c = cos(theta);
    s = sin(theta);
    R = [c, s; -s, c];
    proj = hull * R';
    minX = min(proj(:, 1));
    maxX = max(proj(:, 1));
    minY = min(proj(:, 2));
    maxY = max(proj(:, 2));
    w = maxX - minX;
    h = maxY - minY;
    area = w * h;
    if area < bestArea
        bestArea = area;
        rotW = w;
        rotH = h;
        centerRot = [0.5 * (minX + maxX), 0.5 * (minY + maxY)];
        rotCenter = centerRot * R;
    end
end
end

function order = markerOrder(reference)
[~, order] = ismember(["top_left","top_right","bottom_right","bottom_left"], ...
    string({reference.markers.corner}));
end

function [upright, pxPerMm] = alignPage(image, corners, usable, reference)
pxPerMm = 200 / 25.4;
markers = reference.markers(markerOrder(reference));
target = [[markers.x_mm]', [markers.y_mm]'] * pxPerMm + 0.5;
model = "affine";
if all(usable)
    model = "projective";
end
tform = fitgeotform2d(corners(usable, :), target(usable, :), model);
pageSize = ceil([reference.page_mm.height, reference.page_mm.width] * pxPerMm);
upright = imwarp(image, tform, 'OutputView', imref2d(pageSize), 'FillValues', 255);
end

function [course, detail] = identifyCourse(image, pxPerMm, batch, overrides, courseCodes)
course = "";
overrideRow = find(strcmpi(overrides.Batch, batch), 1);
if ~isempty(overrideRow)
    assigned = overrides.Course(overrideRow);
    if ~ismember(assigned, courseCodes)
        detail = "Course override has no optical template: " + assigned;
    else
        course = assigned;
        detail = "Optical course override.";
    end
    return
end

% The markers have already straightened and oriented the form. OCR reads only its course code.
header = image(round(22 * pxPerMm):round(43 * pxPerMm), ...
    round(14 * pxPerMm):round(145 * pxPerMm));
observed = readHeaderCodes(imbinarize(imadjust(header)));
if isempty(observed)
    observed = readHeaderCodes(header);
end
if isscalar(observed) && ismember(observed, courseCodes)
    course = observed;
    detail = "Optical course code read from the aligned header.";
else
    detail = "Could not confirm the optical course code.";
    if ~isempty(observed)
        detail = detail + " Read: " + strjoin(observed, ", ");
    end
end
end

function observed = readHeaderCodes(header)
result = ocr(header);
matches = regexpi(result.Text, '(?<![A-Z0-9])ME[ \t]*\d{2}[\dA-Z](?![A-Z0-9])', 'match');
observed = unique(upper(regexprep(string(matches), '\s+', '')));
end

function [response, detail, diag] = readResponses(image, pxPerMm, geometry, usable)
response = [];
[imgH, imgW] = size(image);
bubbles = geometry.bubbles;
items = string({bubbles.item});
fractions = zeros(numel(bubbles), 1);
% The same inner disk and fill cutoff apply to every bubble on this form.
innerRatio = 0.70;
fillCutoff = 0.24;

% Estimate black and white reference levels from usable square markers, sampling inward.
ordered = geometry.markers(markerOrder(geometry));
calIdx = find(string({ordered.shape}) == "square" & usable(:)');
if isempty(calIdx)
    calIdx = find(usable(:)');
end
levels = zeros(numel(calIdx), 2);
d = max(1, round(pxPerMm));
halfPageMm = geometry.page_mm.height / 2;
for k = 1:numel(calIdx)
    m = ordered(calIdx(k));
    x = round(m.x_mm * pxPerMm + 0.5);
    y = round(m.y_mm * pxPerMm + 0.5);
    x1 = max(1, x - d); x2 = min(imgW, x + d);
    by1 = max(1, y - d); by2 = min(imgH, y + d);
    if m.y_mm < halfPageMm
        wy1 = max(1, y + 3 * d); wy2 = min(imgH, y + 4 * d);
    else
        wy1 = max(1, y - 4 * d); wy2 = min(imgH, y - 3 * d);
    end
    levels(k, 1) = median(double(image(by1:by2, x1:x2)), 'all');
    levels(k, 2) = median(double(image(wy1:wy2, x1:x2)), 'all');
end
blackLevel = median(levels(:, 1));
whiteLevel = median(levels(:, 2));
if whiteLevel > blackLevel + 15
    inkCutoff = 0.5 * (blackLevel + whiteLevel);
else
    inkCutoff = 145;
end

for k = 1:numel(bubbles)
    bubble = bubbles(k);
    x = bubble.x_mm * pxPerMm + 0.5;
    y = bubble.y_mm * pxPerMm + 0.5;
    r = innerRatio * bubble.radius_mm * pxPerMm;
    xs = max(1, ceil(x - r)):min(imgW, floor(x + r));
    ys = max(1, ceil(y - r)):min(imgH, floor(y + r));
    if isempty(xs) || isempty(ys)
        continue
    end
    disk = (xs - x).^2 + (ys' - y).^2 <= r^2;
    if ~any(disk, 'all')
        continue
    end
    patch = image(ys, xs);
    fractions(k) = mean(double(patch(disk)) < inkCutoff);
end

marked = (fractions >= fillCutoff)';
programMarks = find(marked & items == "program");
if any(items == "program")
    if numel(programMarks) ~= 1
        detail = "Review program selection: expected one BSc/MS/PhD mark.";
        diag = struct('fractions', fractions, 'marked', marked(:), ...
            'applicable', true(numel(bubbles), 1), 'inkCutoff', inkCutoff, ...
            'fillCutoff', fillCutoff, 'program', "Unconfirmed");
        return
    end
    program = string(bubbles(programMarks).value);
else
    program = string(geometry.default_program);
end

questions = unique(items(~ismember(items, ["program","attendance"])), 'stable');
applicable = reshape(arrayfun(@(bubble) any(string(bubble.programs) == program), bubbles), 1, []);
diag = struct('fractions', fractions, 'marked', marked(:), ...
    'applicable', applicable(:), 'inkCutoff', inkCutoff, ...
    'fillCutoff', fillCutoff, 'program', program);

answers = nan(1, numel(questions) + 1);
multiple = strings(0, 1);
for k = 1:numel(questions)
    selected = find(marked & applicable & items == questions(k));
    if isscalar(selected)
        answers(k) = bubbles(selected).value;
    elseif numel(selected) > 1
        multiple(end + 1, 1) = questions(k); %#ok<AGROW>
    end
end

attendance = find(items == "attendance");
markedAttendance = find(marked(attendance));
if isscalar(markedAttendance)
    attVal = regexprep(string(bubbles(attendance(markedAttendance)).value), '[\x{2013}\x{2014}]', '-');
    attIdx = find(attVal == ["0-25%", "25-50%", "50-75%", "75-100%"], 1);
    if ~isempty(attIdx)
        answers(end) = attIdx;
    else
        answers(end) = markedAttendance;
    end
elseif numel(markedAttendance) > 1
    multiple(end + 1, 1) = "Attendance";
end

if all(isnan(answers))
    detail = "No unambiguous answers for " + program + ".";
    return
end

response = addvars(array2table(answers, 'VariableNames', [questions, "Attendance"]), ...
    program, 'Before', 1, 'NewVariableNames', 'Program');
detail = "Optical " + program + ".";
if ~isempty(multiple)
    detail = detail + " Multiple marks left blank: " + strjoin(multiple, ", ") + ".";
end
wrongProgram = marked & ~applicable & ~ismember(items, ["program","attendance"]);
if any(wrongProgram)
    ignoredItems = unique(items(wrongProgram), 'stable');
    detail = detail + " Ignored marks for other program: " + strjoin(ignoredItems, ", ") + ".";
end
end

function writeDiagnostics(runDir, batch, name, loose, upright, pxPerMm, geometry, diag)
if loose
    folder = fullfile(runDir, 'debug', 'optical');
else
    folder = fullfile(runDir, 'debug', 'optical', batch);
end
if ~isfolder(folder)
    mkdir(folder);
end
[~, basename, ext] = fileparts(name);
if strcmpi(ext, '.tiff')
    basename = basename + "_tiff";
end

bubbles = geometry.bubbles;
items = string({bubbles.item})';
programs = arrayfun(@(b) strjoin(string(b.programs), "/"), bubbles);
values = string(cellfun(@string, {bubbles.value}, 'UniformOutput', false))';
inkCol = repmat(round(diag.inkCutoff, 2), numel(bubbles), 1);
writetable(table(items, programs, values, diag.fractions, diag.marked, diag.applicable, inkCol, ...
    'VariableNames', {'Item','Programs','Value','FillFraction','Marked','Applicable','InkCutoff'}), ...
    fullfile(folder, basename + ".csv"));

rgb = repmat(upright, [1 1 3]);
xs = arrayfun(@(b) b.x_mm * pxPerMm + 0.5, bubbles);
ys = arrayfun(@(b) b.y_mm * pxPerMm + 0.5, bubbles);
rs = arrayfun(@(b) b.radius_mm * pxPerMm, bubbles);
circles = [xs(:), ys(:), rs(:)];

groups = {
    diag.marked & diag.applicable,    [0 200 0];
    diag.marked & ~diag.applicable,   [230 180 0];
    ~diag.marked & diag.applicable,   [220 40 40];
    ~diag.marked & ~diag.applicable,  [150 150 150]
};
for g = 1:size(groups, 1)
    mask = groups{g, 1};
    if any(mask)
        rgb = insertShape(rgb, 'Circle', circles(mask, :), 'Color', groups{g, 2}, 'LineWidth', 2);
    end
end
banner = sprintf('%s | Program: %s | InkCutoff: %.1f | FillCutoff: %.2f', ...
    string(geometry.course), diag.program, diag.inkCutoff, diag.fillCutoff);
rgb = insertText(rgb, [round(size(rgb, 2) / 2), size(rgb, 1) - 24], char(banner), ...
    'FontSize', 14, 'TextColor', 'white', 'BoxColor', 'black', 'BoxOpacity', 1, 'AnchorPoint', 'Center');
imwrite(rgb, fullfile(folder, basename + "_overlay.png"));
end

function writeProgramReport(responses, path)
columns = string(responses.Properties.VariableNames(3:end));
writetable(summarize(responses{:, 3:end}, columns), path, 'Sheet', 'Summary', 'UseExcel', false);
writetable(responses, path, 'Sheet', 'Responses', 'UseExcel', false);
end

function summary = summarize(values, columns)
counts = zeros(4, size(values, 2));
for score = 1:4
    counts(score, :) = sum(values == score, 1);
end
totals = sum(counts, 1);
averages = round(([1 2 3 4] * counts) ./ totals, 2);
summary = array2table([counts; averages; totals], 'VariableNames', columns);
summary = addvars(summary, ["1";"2";"3";"4";"Average";"TOTAL"], ...
    'Before', 1, 'NewVariableNames', 'State');
end
