(function () {
    var saveUrl = '{{ phone_verify_save_url|escapejs }}';
    if (!saveUrl) { return; }

    var COOLDOWN_DEFAULT = 60;
    var ROLE_LABELS = { student: 'Student', father: 'Father', mother: 'Mother' };

    function getCsrf() {
        var m = document.cookie.match(/csrftoken=([^;]+)/);
        return m ? decodeURIComponent(m[1]) : '';
    }

    function qs(sel, root) {
        return (root || document).querySelector(sel);
    }

    function cardEl(role) {
        return document.querySelector('[data-adm-phone-card="' + role + '"]');
    }

    function setError(role, msg) {
        var el = qs('[data-adm-phone-error="' + role + '"]');
        if (!el) { return; }
        el.textContent = msg || '';
        el.hidden = !msg;
    }

    function updateProgress(count) {
        var el = document.getElementById('adm-phone-progress-text');
        if (el && typeof count === 'number') {
            el.textContent = count + ' of 3 verified';
        }
        var fill = document.getElementById('adm-phone-progress-fill');
        if (fill && typeof count === 'number') {
            fill.style.width = Math.round((count / 3) * 100) + '%';
        }
    }

    function pendingBodyHtml(role) {
        return ''
            + '<label class="adm-wa-field-label" for="adm-phone-input-' + role + '">Mobile number</label>'
            + '<div class="adm-wa-input-group">'
            + '<span class="adm-wa-input-prefix">+91</span>'
            + '<input type="tel" class="form-control" id="adm-phone-input-' + role + '" '
            + 'data-adm-phone-input="' + role + '" inputmode="numeric" maxlength="10" '
            + 'pattern="[6-9][0-9]{9}" placeholder="10-digit number" autocomplete="tel">'
            + '</div>'
            + '<button type="button" class="btn btn-sm adm-phone-send-btn adm-wa-btn-send" data-adm-phone-send="' + role + '">'
            + '<i class="fab fa-whatsapp"></i> Send OTP on WhatsApp</button>'
            + '<div class="adm-wa-otp-panel adm-phone-otp-block" data-adm-phone-otp-block="' + role + '" hidden>'
            + '<label class="adm-wa-field-label" for="adm-phone-otp-' + role + '">Enter 6-digit OTP</label>'
            + '<input type="text" class="form-control mb-0" id="adm-phone-otp-' + role + '" '
            + 'data-adm-phone-otp="' + role + '" inputmode="numeric" maxlength="6" '
            + 'pattern="[0-9]{6}" placeholder="• • • • • •" autocomplete="one-time-code">'
            + '<button type="button" class="btn btn-sm adm-phone-verify-btn adm-wa-btn-verify" data-adm-phone-verify="' + role + '">'
            + '<i class="fas fa-shield-alt me-1"></i> Verify &amp; save</button>'
            + '<p class="adm-wa-resend-hint" data-adm-phone-resend-hint="' + role + '"></p></div>';
    }

    function verifiedBodyHtml(role, phoneMasked) {
        return ''
            + '<div class="adm-wa-verified-box">'
            + '<div class="adm-wa-verified-box__icon"><i class="fas fa-check"></i></div>'
            + '<div class="adm-wa-verified-box__number" data-adm-phone-display="' + role + '">'
            + '<i class="fab fa-whatsapp" aria-hidden="true"></i> '
            + (phoneMasked || 'Verified')
            + '</div>'
            + '<button type="button" class="btn btn-sm btn-outline-secondary adm-wa-btn-change" data-adm-phone-change="' + role + '">'
            + '<i class="fas fa-pen me-1"></i>Change number</button></div>';
    }

    function setStatusBadge(role, verified) {
        var status = qs('[data-adm-phone-status="' + role + '"]');
        if (!status) { return; }
        if (verified) {
            status.className = 'adm-wa-status adm-phone-card__status adm-wa-status--verified';
            status.innerHTML = '<i class="fas fa-check-circle"></i> Verified';
        } else {
            status.className = 'adm-wa-status adm-phone-card__status adm-wa-status--pending';
            status.textContent = 'Pending';
        }
    }

    function postAction(action, role, extra, done) {
        var fd = new FormData();
        fd.append('action', action);
        fd.append('role', role);
        if (extra) {
            Object.keys(extra).forEach(function (k) {
                fd.append(k, extra[k]);
            });
        }
        fetch(saveUrl, {
            method: 'POST',
            credentials: 'same-origin',
            headers: { 'X-CSRFToken': getCsrf() },
            body: fd
        }).then(function (r) {
            return r.json().then(function (data) {
                return { ok: r.ok, data: data };
            });
        }).then(function (res) {
            done(res.ok, res.data || {});
        }).catch(function () {
            done(false, { error: 'Network error. Try again.' });
        });
    }

    function startCooldown(role, seconds) {
        var hint = qs('[data-adm-phone-resend-hint="' + role + '"]');
        var btn = qs('[data-adm-phone-send="' + role + '"]');
        if (!hint || !btn) { return; }
        var left = seconds;
        btn.disabled = true;
        function tick() {
            if (left <= 0) {
                hint.textContent = 'You can resend OTP now.';
                btn.disabled = false;
                return;
            }
            hint.textContent = 'Resend available in ' + left + 's';
            left -= 1;
            window.setTimeout(tick, 1000);
        }
        tick();
    }

    function showOtpBlock(role) {
        var block = qs('[data-adm-phone-otp-block="' + role + '"]');
        if (block) { block.hidden = false; }
    }

    function markVerified(role, phoneMasked, filledCount) {
        var card = cardEl(role);
        if (!card) { return; }
        card.classList.add('is-done');
        setStatusBadge(role, true);
        var body = card.querySelector('.adm-phone-card__body');
        if (body) {
            body.innerHTML = verifiedBodyHtml(role, phoneMasked);
            var changeBtn = qs('[data-adm-phone-change="' + role + '"]', body);
            if (changeBtn) {
                changeBtn.addEventListener('click', function () { onChange(role); });
            }
        }
        updateProgress(filledCount);
        setError(role, '');
    }

    function renderPending(role) {
        var card = cardEl(role);
        if (!card) { return; }
        card.classList.remove('is-done');
        setStatusBadge(role, false);
        var body = card.querySelector('.adm-phone-card__body');
        if (body) {
            body.innerHTML = pendingBodyHtml(role);
            bindCard(role);
        }
        setError(role, '');
    }

    function onSend(role) {
        setError(role, '');
        var input = qs('[data-adm-phone-input="' + role + '"]');
        var phone = input ? String(input.value || '').replace(/\D/g, '') : '';
        if (!/^[6-9]\d{9}$/.test(phone)) {
            setError(role, 'Enter a valid 10-digit Indian mobile number.');
            return;
        }
        var btn = qs('[data-adm-phone-send="' + role + '"]');
        if (btn) {
            btn.disabled = true;
            btn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sending…';
        }
        postAction('send_otp', role, { phone: phone }, function (ok, data) {
            if (btn) {
                btn.disabled = false;
                btn.innerHTML = '<i class="fab fa-whatsapp"></i> Send OTP on WhatsApp';
            }
            if (!ok) {
                setError(role, data.error || 'Could not send OTP.');
                return;
            }
            showOtpBlock(role);
            var msg = data.message || 'OTP sent on WhatsApp.';
            if (data.dev_otp) {
                msg = 'Dev OTP: ' + data.dev_otp + ' (check server console)';
            }
            var hint = qs('[data-adm-phone-resend-hint="' + role + '"]');
            if (hint) { hint.textContent = msg; }
            startCooldown(role, data.cooldown_seconds || COOLDOWN_DEFAULT);
            var otpInput = qs('[data-adm-phone-otp="' + role + '"]');
            if (otpInput) { otpInput.focus(); }
        });
    }

    function onVerify(role) {
        setError(role, '');
        var phoneInput = qs('[data-adm-phone-input="' + role + '"]');
        var otpInput = qs('[data-adm-phone-otp="' + role + '"]');
        var phone = phoneInput ? String(phoneInput.value || '').replace(/\D/g, '') : '';
        var otp = otpInput ? String(otpInput.value || '').replace(/\D/g, '') : '';
        if (!/^[6-9]\d{9}$/.test(phone)) {
            setError(role, 'Enter a valid 10-digit mobile number.');
            return;
        }
        if (!/^\d{6}$/.test(otp)) {
            setError(role, 'Enter the 6-digit OTP from WhatsApp.');
            return;
        }
        var btn = qs('[data-adm-phone-verify="' + role + '"]');
        if (btn) {
            btn.disabled = true;
            btn.innerHTML = '<i class="fas fa-spinner fa-spin me-1"></i> Verifying…';
        }
        postAction('verify_otp', role, { phone: phone, otp: otp }, function (ok, data) {
            if (btn) {
                btn.disabled = false;
                btn.innerHTML = '<i class="fas fa-shield-alt me-1"></i> Verify &amp; save';
            }
            if (!ok) {
                setError(role, data.error || 'Verification failed.');
                return;
            }
            markVerified(role, data.phone_masked || data.phone || '', data.filled_count);
        });
    }

    function onChange(role) {
        if (!window.confirm('Remove verification for ' + (ROLE_LABELS[role] || role) + ' and enter a new number?')) {
            return;
        }
        postAction('clear', role, {}, function (ok, data) {
            if (!ok) {
                setError(role, data.error || 'Could not reset.');
                return;
            }
            renderPending(role);
            updateProgress(data.filled_count);
        });
    }

    function bindCard(role) {
        var sendBtn = qs('[data-adm-phone-send="' + role + '"]');
        var verifyBtn = qs('[data-adm-phone-verify="' + role + '"]');
        var changeBtn = qs('[data-adm-phone-change="' + role + '"]');
        if (sendBtn) { sendBtn.addEventListener('click', function () { onSend(role); }); }
        if (verifyBtn) { verifyBtn.addEventListener('click', function () { onVerify(role); }); }
        if (changeBtn) { changeBtn.addEventListener('click', function () { onChange(role); }); }
    }

    ['student', 'father', 'mother'].forEach(bindCard);
})();
