    var engineeringBranchOptions = [
        'Computer Engineering',
        'Information Technology',
        'Artificial Intelligence (AI) and Data Science',
        'Artificial Intelligence and Machine Learning',
        'Electronics & Communication',
        'Electronics Engineering (VLSI Design & Technology)',
        'Computer Science & Engineering',
        'Computer Science & Technology',
        'Computer Science & Information Technology',
        'Computer Engineering & Application',
        'Computer Science and Engineering (Artificial Intelligence)',
        'Computer Science and Engineering (Data Science)',
        'Computer Science and Engineering (Cyber Security)',
        'Chemical Engineering',
        'Civil Engineering',
        'Mechanical Engineering',
        'Mechanical Engineering (Industry Integrated)',
        'Robotics and Artificial Intelligence',
        'Computer Science and Design',
        'Mathematics and Computing',
        'Computer Science and Biosciences',
        'Biotechnology'
    ];
    var communicationModeOptions = [
        'Whatsapp Message',
        'Phone Call'
    ];
    var attendanceUpdateFrequencyOptions = [
        'Weekly',
        'Monthly or during exams',
        'Once in a semester',
        'Do not disturb me'
    ];
    var genderOptions = [
        'Male',
        'Female',
        'Others'
    ];
    var engineeringChoiceOptions = [
        "Parent's Choice",
        "Friend's Choice",
        'Personal Choice',
        'No Reason'
    ];
    var reserveCategoryOptions = [
        'GEN',
        'SC',
        'ST',
        'OBC',
        'SEBC',
        'DS',
        'EWS'
    ];
    var physicallyHandicappedOptions = [
        'Yes',
        'No'
    ];
    var parentOccupationOptions = [
        'Govt. Job ( Education-Engineering)',
        'Pvt. Job (Education-Engineering)',
        'Govt. Job (Education-Other than Engineering)',
        'Pvt. Job (Education-Other than Engineering)',
        'Govt. Job (Administrative)',
        'Govt Job ( Tax department )',
        'Govt Job ( Judiciary )',
        'Govt Job ( Police )',
        'Govt. (Core Engineering such as Civil, Mechanical, Electrical, etc..)',
        'Pvt. Job (Core Engineering such as Civil, Mechanical, Electrical, etc..)',
        'Pvt. Job (IT Industry)',
        'Pvt. Job (Non Engineering)',
        'Farmer',
        'Banking',
        'Self Employed (IT Industry)',
        'Self Employed (Core Engineering such as Civil, Mechanical, Electrical, etc.)',
        'Business/Self Employed (Non Engineering)',
        'Housewife',
        'Other'
    ];
    var areaOfWorkOptions = [
        'Information Technology',
        'Chemical',
        'Mechanical',
        'Electrical',
        'Automobile',
        'Electronics',
        'Civil',
        'Management',
        'Pharmacy',
        'Law',
        'Medical',
        'Architecture',
        'Education',
        'HR',
        'Textile',
        'Export - Import',
        'Logistics',
        'Food',
        'Hotel',
        'Tourism',
        'Accounting',
        'Banking',
        'Media',
        'Politics',
        'Finance',
        'Public Administration',
        'Police',
        'Taxation',
        'Agriculture',
        'Any other'
    ];
    var ljSelectionOptions = [
        'Good coaching',
        'Good placement',
        'Location',
        'Strong Parents-Institute Interaction',
        'Choice Filling based on Last Year Merit List, but have No idea of L J',
        'COE-Techfest Activities',
        'Extra Curricular Activities',
        'Unique Education Policy of LJ [ Syllabus & Examination System ]',
        'Unique Concept of STAR Batch'
    ];
    var normalizeText = function (v) {
        return (v || '').replace(/\s+/g, ' ').trim().toLowerCase();
    };
    var swapInputWithSelect = function (input, options, placeholder) {
        if (!input || input.tagName === 'SELECT') { return; }
        if (input.tagName === 'SELECT') { return; }
        var select = document.createElement('select');
        select.name = input.name;
        select.className = input.className.replace(/\bform-control\b/g, '').trim();
        select.classList.add('form-select');
        select.setAttribute('autocomplete', 'off');
        if (input.required) {
            select.required = true;
        }
        if (input.disabled) {
            select.disabled = true;
        }
        var current = (input.value || '').trim();

        var placeholderOpt = document.createElement('option');
        placeholderOpt.value = '';
        placeholderOpt.textContent = placeholder;
        select.appendChild(placeholderOpt);

        options.forEach(function (optLabel) {
            var opt = document.createElement('option');
            opt.value = optLabel;
            opt.textContent = optLabel;
            if (normalizeText(current) === normalizeText(optLabel)) {
                opt.selected = true;
            }
            select.appendChild(opt);
        });

        if (current && !select.value) {
            var custom = document.createElement('option');
            custom.value = current;
            custom.textContent = current + ' (existing)';
            custom.selected = true;
            select.appendChild(custom);
        }
        input.replaceWith(select);
    };
    var splitMultiSelectedValues = function (raw) {
        var v = (raw || '').trim();
        if (!v) { return []; }
        if (v.indexOf('|') !== -1) {
            return v.split('|').map(function (x) { return x.trim(); }).filter(Boolean);
        }
        return [v];
    };
    var swapInputWithMultiSelect = function (input, options, placeholder) {
        if (!input) { return; }
        var currentRaw = (input.value || '').trim();
        var selectedRaw = splitMultiSelectedValues(currentRaw);
        var selectedNorm = {};
        selectedRaw.forEach(function (x) { selectedNorm[normalizeText(x)] = true; });

        var wrap = document.createElement('div');
        wrap.className = 'sif-multi-select-wrap';

        var hint = document.createElement('div');
        hint.className = 'small text-muted mb-1';
        hint.textContent = placeholder || 'Select one or more options';
        wrap.appendChild(hint);

        var select = document.createElement('select');
        select.className = (input.className || '').replace(/\bform-control\b/g, '').trim();
        select.classList.add('form-select');
        select.multiple = true;
        select.size = Math.min(6, Math.max(4, options.length));
        select.setAttribute('autocomplete', 'off');

        options.forEach(function (optLabel) {
            var opt = document.createElement('option');
            opt.value = optLabel;
            opt.textContent = optLabel;
            if (selectedNorm[normalizeText(optLabel)]) {
                opt.selected = true;
            }
            select.appendChild(opt);
        });

        var hidden = document.createElement('input');
        hidden.type = 'hidden';
        hidden.name = input.name;
        if (input.required) {
            hidden.required = true;
        }

        var syncHidden = function () {
            var vals = Array.from(select.selectedOptions).map(function (o) { return (o.value || '').trim(); }).filter(Boolean);
            hidden.value = vals.join(' | ');
        };
        select.addEventListener('change', syncHidden);
        syncHidden();

        wrap.appendChild(select);
        wrap.appendChild(hidden);
        input.replaceWith(wrap);
    };
    var maybeUpgradeEngineeringBranchInput = function (rowTextNorm, input) {
        if (!input || rowTextNorm.indexOf('engineering branch') === -1) { return; }
        swapInputWithSelect(input, engineeringBranchOptions, 'Select engineering branch');
    };
    var maybeApplyCountryDefault = function (rowTextNorm, input) {
        if (!input) { return; }
        var isPersonalPage = /^([1-4])_personal_info/.test(selectedSectionKey || '');
        if (!isPersonalPage) { return; }
        if (rowTextNorm.indexOf('country') === -1) { return; }
        if ((input.value || '').trim()) { return; }
        input.value = 'INDIA';
    };
    var maybeUpgradeCommunicationAndPreferenceInputs = function (rowTextNorm, input, srText) {
        if (!input) { return; }
        srText = (srText || '').replace(/\s+/g, '').trim();
        var isPersonalSheet = /^([1-4])_personal_info/.test(selectedSectionKey || '');
        var isFatherOccupationRow = (
            (isPersonalSheet && srText === '20') ||
            (rowTextNorm.indexOf('father') !== -1 && rowTextNorm.indexOf('occupation') !== -1)
        );
        var isMotherOccupationRow = (
            (isPersonalSheet && srText === '31') ||
            (rowTextNorm.indexOf('mother') !== -1 && rowTextNorm.indexOf('occupation') !== -1)
        );
        if (isFatherOccupationRow || isMotherOccupationRow) {
            swapInputWithSelect(input, parentOccupationOptions, 'Select occupation');
            return;
        }
        if (rowTextNorm.indexOf('gender ( male / female )') !== -1 || rowTextNorm.indexOf('gender ( male/female )') !== -1) {
            swapInputWithSelect(input, genderOptions, 'Select gender');
            return;
        }
        if (rowTextNorm.indexOf('reserve category') !== -1) {
            swapInputWithSelect(input, reserveCategoryOptions, 'Select reserve category');
            return;
        }
        if (rowTextNorm.indexOf('is physically handicapped') !== -1) {
            swapInputWithSelect(input, physicallyHandicappedOptions, 'Select Yes/No');
            return;
        }
        if (rowTextNorm.indexOf('occupation ( govt. job / pvt. job / business )') !== -1) {
            swapInputWithSelect(input, parentOccupationOptions, 'Select occupation');
            return;
        }
        if (rowTextNorm.indexOf('area of work of company') !== -1) {
            swapInputWithSelect(input, areaOfWorkOptions, 'Select area of work');
            return;
        }
        if (
            rowTextNorm.indexOf('are you planning for overseas education within 1 year') !== -1 ||
            rowTextNorm.indexOf('did you visit ljiet before taking admission') !== -1 ||
            rowTextNorm.indexOf('did you attend our counselling before taking admission') !== -1 ||
            rowTextNorm.indexOf('did you attend our bridge course before taking admission') !== -1
        ) {
            swapInputWithSelect(input, physicallyHandicappedOptions, 'Select Yes/No');
            return;
        }
        if (rowTextNorm.indexOf('prefered mode of communication from teacher to parent') !== -1) {
            swapInputWithSelect(input, communicationModeOptions, 'Select preferred communication mode');
            return;
        }
        if (
            rowTextNorm.indexOf('attendance & result updates regularly') !== -1 ||
            rowTextNorm.indexOf('attendance and result updates regularly') !== -1
        ) {
            swapInputWithSelect(input, attendanceUpdateFrequencyOptions, 'Select update frequency');
            return;
        }
        if (rowTextNorm.indexOf('why did you opt for engineering') !== -1) {
            swapInputWithSelect(input, engineeringChoiceOptions, 'Select engineering choice reason');
            return;
        }
        if (rowTextNorm.indexOf('why you have selected l. j.') !== -1 || rowTextNorm.indexOf('why you have selected l j') !== -1) {
            swapInputWithMultiSelect(input, ljSelectionOptions, 'Select one or more reasons for choosing L. J.');
        }
    };
    var parseToIsoDate = function (raw) {
        var v = (raw || '').trim();
        if (!v) { return ''; }
        if (/^\d{4}-\d{2}-\d{2}$/.test(v)) { return v; }
        var m1 = v.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
        if (m1) {
            var d = m1[1].padStart(2, '0');
            var m = m1[2].padStart(2, '0');
            return m1[3] + '-' + m + '-' + d;
        }
        var m2 = v.match(/^(\d{1,2})-([A-Za-z]{3,9})-(\d{4})$/);
        if (!m2) { return ''; }
        var monMap = {
            jan: '01', january: '01',
            feb: '02', february: '02',
            mar: '03', march: '03',
            apr: '04', april: '04',
            may: '05',
            jun: '06', june: '06',
            jul: '07', july: '07',
            aug: '08', august: '08',
            sep: '09', sept: '09', september: '09',
            oct: '10', october: '10',
            nov: '11', november: '11',
            dec: '12', december: '12'
        };
        var mm = monMap[(m2[2] || '').toLowerCase()];
        if (!mm) { return ''; }
        return m2[3] + '-' + mm + '-' + m2[1].padStart(2, '0');
    };
    var maybeUpgradeDateOfBirthInput = function (rowTextNorm, input) {
        if (!input) { return; }
        if (rowTextNorm.indexOf('date of birth') === -1) { return; }
        var currentRaw = input.value || '';
        var iso = parseToIsoDate(currentRaw);
        input.setAttribute('type', 'date');
        input.setAttribute('placeholder', 'YYYY-MM-DD');
        if (iso) { input.value = iso; }
    };
    var rows = document.querySelectorAll('#sif-edit-form .sif-table tbody tr');
    rows.forEach(function (tr) {
        var cells = tr.querySelectorAll('td.label-cell, td.plain-cell');
        var text = '';
        cells.forEach(function (td) { text += ' ' + (td.textContent || ''); });
        var n = text.replace(/\s+/g, ' ').trim().toLowerCase();
        var firstCell = tr.querySelector('td');
        var sr = firstCell ? (firstCell.textContent || '').replace(/\s+/g, '').trim() : '';
        var excluded = !!(blueExclusions[selectedSectionKey] && blueExclusions[selectedSectionKey][sr]);
        if (!n) { return; }
        var hit = importantSnippets.some(function (s) { return n.indexOf(s) !== -1; });
        if (hit && !excluded) {
            tr.classList.add('important-row');
            tr.querySelectorAll('td.value-cell').forEach(function (td) { td.classList.add('important-field'); });
            tr.querySelectorAll('td.label-cell').forEach(function (td) { td.classList.add('important-label'); });
        } else if (excluded) {
            tr.classList.remove('important-row');
            tr.querySelectorAll('td.value-cell').forEach(function (td) { td.classList.remove('important-field'); });
            tr.querySelectorAll('td.label-cell').forEach(function (td) { td.classList.remove('important-label'); });
        }
        var input = tr.querySelector('td.value-cell input.form-control');
        if (sifAdmissionDitto) {
            if (input) {
                maybeApplyCountryDefault(n, input);
                maybeUpgradeDateOfBirthInput(n, input);
                maybeUpgradeEngineeringBranchInput(n, input);
                maybeUpgradeCommunicationAndPreferenceInputs(n, input, sr);
            }
        }
        input = tr.querySelector('td.value-cell input.form-control');
        if (!input) { return; }
        if (n.indexOf('aadhar card no') !== -1 || n.indexOf('aadhaar card no') !== -1) {
            input.setAttribute('data-validate', 'aadhar');
            input.setAttribute('pattern', '\\d{12}');
            input.setAttribute('inputmode', 'numeric');
            input.setAttribute('maxlength', '12');
            input.setAttribute('title', MSG_AADHAR);
        } else if (n.indexOf("student's mobile no") !== -1 || n.indexOf("father's mobile no") !== -1) {
            input.setAttribute('data-validate', 'mobile10');
            input.setAttribute('pattern', '\\d{10}');
            input.setAttribute('inputmode', 'numeric');
            input.setAttribute('maxlength', '10');
            input.setAttribute('title', MSG_MOBILE);
        }
    });

    var inputs = document.querySelectorAll('#sif-edit-form input[data-validate="aadhar"], #sif-edit-form input[data-validate="mobile10"]');
    var ensureInlineError = function (inp) {
        var td = inp.closest('td');
        if (!td) { return null; }
        var el = td.querySelector('.sif-inline-error');
        if (!el) {
            el = document.createElement('div');
            el.className = 'sif-inline-error text-danger small mt-1';
            td.appendChild(el);
        }
        return el;
    };
    inputs.forEach(function (inp) {
        var errEl = ensureInlineError(inp);
        var showError = function (msg) {
            if (!errEl) { return; }
            errEl.textContent = msg || '';
            errEl.style.display = msg ? '' : 'none';
        };
        var showState = function () {
            var mode = inp.getAttribute('data-validate') || '';
            var need = mode === 'aadhar' ? 12 : 10;
            var v = inp.value || '';
            v = v.replace(/\D/g, '').slice(0, need);
            if (v !== inp.value) { inp.value = v; }
            if (v.length === 0) {
                inp.setCustomValidity('');
                inp.classList.remove('is-invalid');
                showError('');
                return;
            }
            if (v.length !== need) {
                inp.setCustomValidity(
                    mode === 'aadhar'
                        ? MSG_AADHAR
                        : MSG_MOBILE
                );
                inp.classList.add('is-invalid');
                showError(inp.validationMessage || (mode === 'aadhar' ? MSG_AADHAR : MSG_MOBILE));
            } else {
                inp.setCustomValidity('');
                inp.classList.remove('is-invalid');
                showError('');
            }
        };
        inp.addEventListener('invalid', function () {
            var mode = inp.getAttribute('data-validate') || '';
            var need = mode === 'aadhar' ? 12 : 10;
            var v = (inp.value || '').replace(/\D/g, '');
            if (v.length > 0 && v.length !== need) {
                inp.setCustomValidity(mode === 'aadhar' ? MSG_AADHAR : MSG_MOBILE);
                showError(inp.validationMessage || (mode === 'aadhar' ? MSG_AADHAR : MSG_MOBILE));
            } else {
                showError('');
            }
        });
        inp.addEventListener('input', showState);
        inp.addEventListener('blur', showState);
    });
    var form = document.getElementById('sif-edit-form');
    if (form) {
        form.addEventListener('invalid', function (e) {
            var el = e.target;
            if (!el || typeof el.setCustomValidity !== 'function') { return; }
            if (!el.hasAttribute('required')) { return; }
            if (el.validity.valueMissing) {
                el.setCustomValidity(REQ_FIELD_MSG);
            }
        }, true);
        form.addEventListener('input', function (e) {
            var t = e.target;
            if (t && typeof t.setCustomValidity === 'function') { t.setCustomValidity(''); }
        }, true);
        form.addEventListener('change', function (e) {
            var t = e.target;
            if (t && typeof t.setCustomValidity === 'function') { t.setCustomValidity(''); }
        }, true);
        form.addEventListener('submit', function (e) {
            var bad = null;
            inputs.forEach(function (inp) {
                var mode = inp.getAttribute('data-validate') || '';
                var need = mode === 'aadhar' ? 12 : 10;
                var v = (inp.value || '').replace(/\D/g, '');
                if (v && v.length !== need && !bad) { bad = inp; }
            });
            if (bad) {
                e.preventDefault();
                bad.reportValidity();
                bad.focus();
                var mode = bad.getAttribute('data-validate') || '';
                var td = bad.closest('td');
                var el = td ? td.querySelector('.sif-inline-error') : null;
                if (el) {
                    el.textContent = mode === 'aadhar' ? MSG_AADHAR : MSG_MOBILE;
                    el.style.display = '';
                }
            }
        });
    }

    var textInputs = document.querySelectorAll('#sif-edit-form input.form-control[type="text"]');
    textInputs.forEach(function (inp) {
        inp.addEventListener('input', function () {
            if (inp.value) { inp.value = inp.value.toUpperCase(); }
        });
        inp.addEventListener('blur', function () {
            if (inp.value) { inp.value = inp.value.toUpperCase(); }
        });
    });
