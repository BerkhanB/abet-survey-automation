function overrides = abet_load_overrides(termDir)
%ABET_LOAD_OVERRIDES Load and validate per-batch course overrides for a term.
file = fullfile(termDir, 'course_overrides.csv');
overrides = table(strings(0, 1), strings(0, 1), 'VariableNames', {'Batch', 'Course'});
if ~isfile(file)
    return
end

opts = detectImportOptions(file);
if ~all(ismember({'Batch', 'Course'}, opts.VariableNames))
    error('ABET:InvalidOverrides', 'Use Batch and Course columns in %s.', file);
end
opts = setvartype(opts, {'Batch', 'Course'}, 'string');
overrides = readtable(file, opts);
overrides.Batch = strtrim(overrides.Batch);
overrides.Course = upper(strtrim(overrides.Course));
if any(ismissing(overrides.Batch) | strlength(overrides.Batch) == 0) || ...
        any(ismissing(overrides.Course) | strlength(overrides.Course) == 0) || ...
        numel(unique(lower(overrides.Batch))) ~= height(overrides)
    error('ABET:InvalidOverrides', 'Use one row per batch and a non-empty course in %s.', file);
end
end
