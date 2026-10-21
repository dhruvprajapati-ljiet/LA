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
        'Transgender'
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
        'Doctor- Govt Job',
        'Doctor- Private Job',
        'Doctor- Private Clinic/Hospital',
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
    var hscTrailOptions = ['1', '2', '3'];
    var bloodGroupOptions = ['A+', 'A-', 'B+', 'B-', 'AB+', 'AB-', 'O+', 'O-', 'Other'];
    var mediumOfStudyOptions = ['Eng', 'Guj', 'Hindi', 'Other'];
    var boardInSchoolOptions = ['ICSE', 'CBSE', 'GSEB', 'NIOS', 'Other'];
    var hostelHomeOptions = ['Hostel', 'Home', 'PG'];
    var modeOfTransportOptions = ['Personal', 'Public', 'College'];
    var DOB_MONTH_DISPLAY = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sept', 'Oct', 'Nov', 'Dec'];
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
            custom.textContent = current;
            custom.selected = true;
            select.appendChild(custom);
        }
        input.replaceWith(select);
    };
    var swapInputWithSelectAndOtherText = function (input, options, placeholder, otherPlaceholder) {
        if (!input) { return; }
        var current = (input.value || '').trim();
        var wrap = document.createElement('div');
        wrap.className = 'sif-select-wrap';

        var select = document.createElement('select');
        select.className = input.className.replace(/\bform-control\b/g, '').trim();
        select.classList.add('form-select');
        select.setAttribute('autocomplete', 'off');

        var placeholderOpt = document.createElement('option');
        placeholderOpt.value = '';
        placeholderOpt.textContent = placeholder || 'Select option';
        select.appendChild(placeholderOpt);

        var norm = normalizeText(current);
        var matched = false;
        options.forEach(function (optLabel) {
            var opt = document.createElement('option');
            opt.value = optLabel;
            opt.textContent = optLabel;
            if (norm && norm === normalizeText(optLabel)) {
                opt.selected = true;
                matched = true;
            }
            select.appendChild(opt);
        });

        var hidden = document.createElement('input');
        hidden.type = 'hidden';
        hidden.name = input.name;
        hidden.id = input.id;
        if (input.required) { hidden.required = true; }

        var otherInput = document.createElement('input');
        otherInput.type = 'text';
        otherInput.className = 'form-control form-control-sm mt-1';
        otherInput.placeholder = otherPlaceholder || 'Enter other value';
        otherInput.style.display = 'none';
        otherInput.autocomplete = 'off';

        var otherOptionLabel = options.find(function (x) { return normalizeText(x) === 'other'; }) || 'Other';
        if (current && !matched) {
            select.value = otherOptionLabel;
            otherInput.value = current;
            otherInput.style.display = '';
        }

        var sync = function () {
            var sel = (select.value || '').trim();
            if (normalizeText(sel) === 'other') {
                otherInput.style.display = '';
                hidden.value = (otherInput.value || '').trim();
            } else {
                otherInput.style.display = 'none';
                hidden.value = sel;
            }
        };
        select.addEventListener('change', sync);
        otherInput.addEventListener('input', sync);
        sync();

        wrap.appendChild(select);
        wrap.appendChild(otherInput);
        wrap.appendChild(hidden);
        input.replaceWith(wrap);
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
        // Keep parent educational qualification fields as free text only (never dropdown).
        var rc = (rowTextNorm || '').replace(/[^a-z]/gi, '').toLowerCase();
        var isParentQualificationRow = (
            (rc.indexOf('father') !== -1 || rc.indexOf('mother') !== -1) &&
            rc.indexOf('qualif') !== -1 &&
            (rc.indexOf('educat') !== -1 || rc.indexOf('education') !== -1 || rc.indexOf('edu') !== -1)
        );
        if (isParentQualificationRow) {
            // Keep these as free text inputs (no dropdown).
            return;
        }
        var isFatherOccupationRow = (
            (rowTextNorm.indexOf('father') !== -1 && rowTextNorm.indexOf('occupation') !== -1)
        );
        var isMotherOccupationRow = (
            (rowTextNorm.indexOf('mother') !== -1 && rowTextNorm.indexOf('occupation') !== -1)
        );
        if (isFatherOccupationRow || isMotherOccupationRow) {
            swapInputWithSelectAndOtherText(input, parentOccupationOptions, 'Select occupation');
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
            return;
        }
        if (rowTextNorm.indexOf('no. of trail') !== -1 && rowTextNorm.indexOf('hsc') !== -1) {
            swapInputWithSelect(input, hscTrailOptions, 'Select number of trail(s)');
            return;
        }
        if (rowTextNorm.indexOf('blood group') !== -1) {
            swapInputWithSelectAndOtherText(input, bloodGroupOptions, 'Select blood group', 'Enter blood group');
            return;
        }
        if (rowTextNorm.indexOf('medium of study') !== -1) {
            swapInputWithSelect(input, mediumOfStudyOptions, 'Select medium of study');
            return;
        }
        if (rowTextNorm.indexOf('board in school') !== -1) {
            swapInputWithSelect(input, boardInSchoolOptions, 'Select board');
            return;
        }
        if (rowTextNorm.indexOf('hostel / home') !== -1 || rowTextNorm.indexOf('hostel/home') !== -1) {
            swapInputWithSelect(input, hostelHomeOptions, 'Select Hostel, Home or PG');
            return;
        }
        if (rowTextNorm.indexOf('mode of transport') !== -1) {
            swapInputWithSelect(input, modeOfTransportOptions, 'Select mode of transport');
            return;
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
    var isoToDobDisplay = function (iso) {
        if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) { return ''; }
        var p = iso.split('-');
        var mo = parseInt(p[1], 10);
        var d = parseInt(p[2], 10);
        if (mo < 1 || mo > 12) { return ''; }
        return String(d).padStart(2, '0') + '-' + DOB_MONTH_DISPLAY[mo - 1] + '-' + p[0];
    };
    var maybeUpgradeDateOfBirthInput = function (rowTextNorm, input) {
        if (!input) { return; }
        if (rowTextNorm.indexOf('date of birth') === -1) { return; }

        var wrap = document.createElement('div');
        wrap.className = 'sif-dob-field-wrap';

        var hint = document.createElement('div');
        hint.className = 'small text-muted mb-1';
        hint.textContent = 'Select date from calendar — shown as dd-Mon-yyyy (e.g. 09-Sept-1998)';

        var picker = document.createElement('input');
        picker.type = 'date';
        picker.className = 'form-control form-control-sm sif-dob-picker';
        picker.setAttribute('autocomplete', 'bday');
        picker.setAttribute('title', 'Select date of birth from calendar');
        if (input.required) { picker.required = true; }
        if (input.disabled) { picker.disabled = true; }
        if (input.readOnly) { picker.readOnly = true; }

        var display = document.createElement('input');
        display.type = 'text';
        display.readOnly = true;
        display.className = 'form-control form-control-sm sif-dob-display mt-1';
        display.placeholder = 'dd-Mon-yyyy e.g. 09-Sept-1998';
        display.tabIndex = -1;

        var hidden = document.createElement('input');
        hidden.type = 'hidden';
        hidden.name = input.name;
        hidden.id = input.id;
        hidden.className = 'sif-dob-hidden';
        hidden.setAttribute('data-validate', 'dob');

        var applyFromIso = function (iso) {
            if (!iso) {
                hidden.value = '';
                display.value = '';
                display.style.display = 'none';
                picker.value = '';
                return;
            }
            var fmt = isoToDobDisplay(iso);
            hidden.value = fmt;
            display.value = fmt;
            display.style.display = '';
            picker.value = iso;
            hidden.setCustomValidity('');
            picker.setCustomValidity('');
        };

        var initialIso = parseToIsoDate(input.value || '');
        if (initialIso) {
            applyFromIso(initialIso);
        } else {
            display.style.display = 'none';
        }

        picker.addEventListener('change', function () {
            applyFromIso(picker.value || '');
        });

        wrap.appendChild(hint);
        wrap.appendChild(picker);
        wrap.appendChild(display);
        wrap.appendChild(hidden);
        input.replaceWith(wrap);
    };
    var digitValidationMessage = function (mode) {
        if (mode === 'aadhar') { return MSG_AADHAR; }
        if (mode === 'abc12') { return MSG_ABC; }
        if (mode === 'mobile10') { return MSG_MOBILE; }
        if (mode === 'pin6') { return MSG_PIN; }
        return '';
    };
    var digitValidationNeed = function (mode) {
        if (mode === 'aadhar' || mode === 'abc12') { return 12; }
        if (mode === 'mobile10') { return 10; }
        if (mode === 'pin6') { return 6; }
        return 0;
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
        if (input) {
            maybeApplyCountryDefault(n, input);
            maybeUpgradeDateOfBirthInput(n, input);
            maybeUpgradeEngineeringBranchInput(n, input);
            maybeUpgradeCommunicationAndPreferenceInputs(n, input, sr);
        }
        // Failsafe: if parent educational qualification got converted, force it back to text input.
        var nCompact = (n || '').replace(/[^a-z]/gi, '').toLowerCase();
        var forceQualificationText = (
            (nCompact.indexOf('father') !== -1 || nCompact.indexOf('mother') !== -1) &&
            nCompact.indexOf('qualif') !== -1 &&
            (nCompact.indexOf('educat') !== -1 || nCompact.indexOf('education') !== -1 || nCompact.indexOf('edu') !== -1)
        );
        if (forceQualificationText) {
            var sw = tr.querySelector('.sif-select-wrap');
            if (sw) {
                var hidden = sw.querySelector('input[type="hidden"][name]');
                var sel = sw.querySelector('select.sif-upgraded-select');
                if (hidden && sel) {
                    var txt = document.createElement('input');
                    txt.type = 'text';
                    txt.name = hidden.name;
                    txt.className = 'form-control form-control-sm';
                    txt.value = (hidden.value || sel.value || '').trim();
                    if (hidden.required) { txt.required = true; }
                    sw.replaceWith(txt);
                }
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
        } else if (n.indexOf("student's abc id") !== -1) {
            input.setAttribute('data-validate', 'abc12');
            input.setAttribute('pattern', '\\d{12}');
            input.setAttribute('inputmode', 'numeric');
            input.setAttribute('maxlength', '12');
            input.setAttribute('title', MSG_ABC);
        } else if (
            n.indexOf("student's mobile no") !== -1 ||
            (n.indexOf("father's mobile no") !== -1 && n.indexOf('other no') === -1) ||
            (n.indexOf('mother') !== -1 && n.indexOf('mobile') !== -1)
        ) {
            input.setAttribute('data-validate', 'mobile10');
            input.setAttribute('pattern', '\\d{10}');
            input.setAttribute('inputmode', 'numeric');
            input.setAttribute('maxlength', '10');
            input.setAttribute('title', MSG_MOBILE);
        } else if (n.indexOf('pin code') !== -1) {
            input.setAttribute('data-validate', 'pin6');
            input.setAttribute('pattern', '\\d{6}');
            input.setAttribute('inputmode', 'numeric');
            input.setAttribute('maxlength', '6');
            input.setAttribute('title', MSG_PIN);
        }
    });

    var inputs = document.querySelectorAll(
        '#sif-edit-form input[data-validate="aadhar"], #sif-edit-form input[data-validate="abc12"], #sif-edit-form input[data-validate="mobile10"], #sif-edit-form input[data-validate="pin6"]'
    );
    var dobInputs = document.querySelectorAll('#sif-edit-form .sif-dob-field-wrap input.sif-dob-hidden[data-validate="dob"]');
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
            var need = digitValidationNeed(mode);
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
                var msg = digitValidationMessage(mode);
                inp.setCustomValidity(msg);
                inp.classList.add('is-invalid');
                showError(inp.validationMessage || msg);
            } else {
                inp.setCustomValidity('');
                inp.classList.remove('is-invalid');
                showError('');
            }
        };
        inp.addEventListener('invalid', function () {
            var mode = inp.getAttribute('data-validate') || '';
            var need = digitValidationNeed(mode);
            var v = (inp.value || '').replace(/\D/g, '');
            if (v.length > 0 && v.length !== need) {
                var msgInv = digitValidationMessage(mode);
                inp.setCustomValidity(msgInv);
                showError(inp.validationMessage || msgInv);
            } else {
                showError('');
            }
        });
        inp.addEventListener('input', showState);
        inp.addEventListener('blur', showState);
    });
    dobInputs.forEach(function (hiddenInp) {
        var wrap = hiddenInp.closest('.sif-dob-field-wrap');
        var pickerEl = wrap ? wrap.querySelector('.sif-dob-picker') : null;
        var errEl = pickerEl ? ensureInlineError(pickerEl) : ensureInlineError(hiddenInp);
        var showDobState = function () {
            var v = (hiddenInp.value || '').trim();
            if (!v) {
                hiddenInp.setCustomValidity('');
                if (pickerEl) { pickerEl.setCustomValidity(''); pickerEl.classList.remove('is-invalid'); }
                if (errEl) { errEl.textContent = ''; errEl.style.display = 'none'; }
                return;
            }
            if (!parseToIsoDate(v)) {
                hiddenInp.setCustomValidity(MSG_DOB);
                if (pickerEl) {
                    pickerEl.setCustomValidity(MSG_DOB);
                    pickerEl.classList.add('is-invalid');
                }
                if (errEl) { errEl.textContent = MSG_DOB; errEl.style.display = ''; }
            } else {
                hiddenInp.setCustomValidity('');
                if (pickerEl) { pickerEl.setCustomValidity(''); pickerEl.classList.remove('is-invalid'); }
                if (errEl) { errEl.textContent = ''; errEl.style.display = 'none'; }
            }
        };
        if (pickerEl) {
            pickerEl.addEventListener('change', showDobState);
            pickerEl.addEventListener('blur', showDobState);
        }
    });
    var fillEmptyOptionalFieldsWithDash = function (f) {
        if (!f) { return; }
        // Phone-call sheets (less attendance / poor result / other): leave blank rows empty.
        // Auto "-" made every row look filled and blocked Risk → SIF phone-log sync.
        var sectionKeyEl = f.querySelector('input[name="section_key"]');
        var sectionKey = sectionKeyEl ? String(sectionKeyEl.value || '') : '';
        if (
            sectionKey.indexOf('_sif_merge_phone_') === 0 ||
            sectionKey.indexOf('phone_call') !== -1 ||
            document.querySelector('.sif-phone-less-page, .sif-phone-poor-page, .sif-phone-other-page')
        ) {
            return;
        }
        var reqSet = {};
        var rkEl = document.getElementById('admission-sif-required-keys');
        if (rkEl && rkEl.textContent) {
            try {
                JSON.parse(rkEl.textContent).forEach(function (k) {
                    if (k) { reqSet[k] = true; }
                });
            } catch (parseErr) { /* ignore */ }
        }
        f.querySelectorAll('[required]').forEach(function (el) {
            var m = (el.name || '').match(/^field_(.+)$/);
            if (m) { reqSet[m[1]] = true; }
        });
        var controlIsEmpty = function (ctrl) {
            if (!ctrl || ctrl.disabled || ctrl.readOnly) { return false; }
            if (ctrl.type === 'hidden' && ctrl.closest('.sif-multi-select-wrap')) {
                return !(String(ctrl.value || '').trim());
            }
            if (ctrl.tagName === 'SELECT') {
                return ctrl.value === '' || ctrl.value === null;
            }
            return !(String(ctrl.value || '').trim());
        };
        var setDash = function (ctrl) {
            if (ctrl.type === 'hidden' && ctrl.closest('.sif-select-wrap')) {
                var sw = ctrl.closest('.sif-select-wrap');
                var sel = sw ? sw.querySelector('select') : null;
                if (sel) {
                    sel.value = '';
                    ctrl.value = '-';
                } else {
                    ctrl.value = '-';
                }
                return;
            }
            if (ctrl.tagName === 'SELECT') {
                if (!ctrl.querySelector('option[value="-"]')) {
                    var dashOpt = document.createElement('option');
                    dashOpt.value = '-';
                    dashOpt.textContent = '-';
                    ctrl.appendChild(dashOpt);
                }
                ctrl.value = '-';
                return;
            }
            ctrl.value = '-';
        };
        f.querySelectorAll('[name^="field_"]').forEach(function (ctrl) {
            var m = (ctrl.name || '').match(/^field_(.+)$/);
            if (!m || reqSet[m[1]]) { return; }
            if (!controlIsEmpty(ctrl)) { return; }
            setDash(ctrl);
        });
    };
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
            var actionEl = e.submitter;
            var act = actionEl && actionEl.getAttribute('name') === 'action'
                ? (actionEl.value || '').trim().toLowerCase()
                : '';
            if (act === 'save' || act === 'save_and_next') {
                fillEmptyOptionalFieldsWithDash(form);
            }
            if (act && act !== 'save' && act !== 'save_and_next') { return; }

            var bad = null;
            inputs.forEach(function (inp) {
                if (inp.disabled || inp.readOnly) { return; }
                var mode = inp.getAttribute('data-validate') || '';
                var need = digitValidationNeed(mode);
                var v = (inp.value || '').replace(/\D/g, '');
                if (v && v.length !== need && !bad) { bad = inp; }
            });
            if (!bad) {
                dobInputs.forEach(function (hiddenInp) {
                    var wrap = hiddenInp.closest('.sif-dob-field-wrap');
                    var pickerEl = wrap ? wrap.querySelector('.sif-dob-picker') : null;
                    if (pickerEl && (pickerEl.disabled || pickerEl.readOnly)) { return; }
                    var v = (hiddenInp.value || '').trim();
                    if (v && !parseToIsoDate(v) && !bad) { bad = pickerEl || hiddenInp; }
                });
            }
            if (!bad && typeof sifAdmissionDitto !== 'undefined' && sifAdmissionDitto) {
                var reqKeys = [];
                try {
                    var rkEl = document.getElementById('admission-sif-required-keys');
                    if (rkEl && rkEl.textContent) {
                        reqKeys = JSON.parse(rkEl.textContent);
                    }
                } catch (reqErr) { reqKeys = []; }
                var ri, key, ctrl, empty, pickerForDob;
                for (ri = 0; ri < reqKeys.length; ri++) {
                    key = reqKeys[ri];
                    if (!key) { continue; }
                    pickerForDob = form.querySelector(
                        '.sif-dob-field-wrap input.sif-dob-hidden[name="field_' + String(key).replace(/"/g, '') + '"]'
                    );
                    if (pickerForDob) {
                        ctrl = pickerForDob;
                        empty = !(String(ctrl.value || '').trim());
                        if (empty && !bad) {
                            var wrapD = ctrl.closest('.sif-dob-field-wrap');
                            bad = (wrapD && wrapD.querySelector('.sif-dob-picker')) || ctrl;
                        }
                        continue;
                    }
                    ctrl = form.querySelector('[name="field_' + String(key).replace(/"/g, '') + '"]');
                    if (!ctrl || ctrl.disabled || ctrl.readOnly) { continue; }
                    if (ctrl.type === 'hidden' && ctrl.closest('.sif-multi-select-wrap')) {
                        empty = !(String(ctrl.value || '').trim());
                    } else if (ctrl.tagName === 'SELECT') {
                        empty = ctrl.value === '' || ctrl.value === null;
                    } else {
                        empty = !(String(ctrl.value || '').trim());
                    }
                    if (empty && !bad) { bad = ctrl; }
                }
            }
            if (bad) {
                e.preventDefault();
                if (typeof bad.reportValidity === 'function') { bad.reportValidity(); }
                try { bad.focus(); bad.scrollIntoView({ block: 'center', behavior: 'smooth' }); } catch (focusErr) {}
                var mode = bad.getAttribute('data-validate') || '';
                if (!mode && bad.classList.contains('sif-dob-picker')) { mode = 'dob'; }
                var td = bad.closest('td');
                var el = td ? td.querySelector('.sif-inline-error') : null;
                if (el) {
                    el.textContent = mode === 'dob'
                        ? MSG_DOB
                        : (bad.validity && bad.validity.valueMissing ? REQ_FIELD_MSG : digitValidationMessage(mode));
                    el.style.display = '';
                }
            }
        });
    }

    var textInputs = document.querySelectorAll('#sif-edit-form input.form-control[type="text"]');
    textInputs.forEach(function (inp) {
        if (inp.classList.contains('sif-dob-display')) { return; }
        inp.addEventListener('input', function () {
            if (inp.classList.contains('sif-dob-display')) { return; }
            if (inp.value) { inp.value = inp.value.toUpperCase(); }
        });
        inp.addEventListener('blur', function () {
            if (inp.classList.contains('sif-dob-display')) { return; }
            if (inp.value) { inp.value = inp.value.toUpperCase(); }
        });
    });
