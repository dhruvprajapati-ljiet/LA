(function () {
    var saveUrl = '{{ signature_save_url|escapejs }}';
    if (!saveUrl) { return; }
    var sifSectionKey = '{{ selected_section.key|escapejs }}';
    if (!sifSectionKey) {
        var skInput = document.querySelector('form input[name="section_key"]');
        if (skInput && skInput.value) { sifSectionKey = skInput.value; }
    }

    var modal = document.getElementById('adm-sig-modal');
    var canvas = document.getElementById('adm-sig-canvas');
    if (!modal || !canvas) { return; }

    var ctx = canvas.getContext('2d');
    var existingWrap = document.getElementById('adm-sig-existing-wrap');
    var drawWrap = document.getElementById('adm-sig-draw-wrap');
    var existingImg = document.getElementById('adm-sig-existing-img');
    var titleEl = document.getElementById('adm-sig-modal-title');
    var errEl = document.getElementById('adm-sig-error');
    var btnSave = document.getElementById('adm-sig-btn-save');
    var btnClear = document.getElementById('adm-sig-btn-clear');
    var btnReplace = document.getElementById('adm-sig-btn-replace');
    var btnRemove = document.getElementById('adm-sig-btn-remove');

    var currentRole = '';
    var drawing = false;
    var hasStroke = false;
    var labels = {
        father: "Father's signature",
        mother: "Mother's signature",
        student: "Student's signature"
    };
    var SIG_INK = '#2563eb';

    function roleLabel(role) {
        if (labels[role]) { return labels[role]; }
        if (role && role.indexOf('|') >= 0) {
            var parts = role.split('|');
            var who = parts[parts.length - 1];
            return (who === 'mother' ? "Mother's" : "Father's") + ' signature (this visit)';
        }
        return 'Draw signature';
    }

    function getCsrf() {
        var m = document.cookie.match(/csrftoken=([^;]+)/);
        return m ? decodeURIComponent(m[1]) : '';
    }

    function showError(msg) {
        if (!errEl) { return; }
        if (msg) {
            errEl.textContent = msg;
            errEl.hidden = false;
        } else {
            errEl.textContent = '';
            errEl.hidden = true;
        }
    }

    function fitCanvas() {
        var wrap = canvas.parentElement;
        if (!wrap) { return; }
        var isMobile = window.innerWidth < 768;
        var wrapW = wrap.clientWidth || (isMobile ? window.innerWidth - 24 : 880);
        var w = Math.max(320, Math.floor(wrapW - 4));
        var wrapH = wrap.clientHeight || 0;
        var h;
        if (wrapH > 80) {
            h = Math.floor(wrapH - 4);
        } else if (isMobile) {
            h = Math.max(280, Math.round(window.innerHeight * 0.5));
        } else {
            h = Math.max(300, Math.round(w * 0.42));
        }
        canvas.width = w;
        canvas.height = h;
        ctx.fillStyle = '#fff';
        ctx.fillRect(0, 0, w, h);
        ctx.strokeStyle = SIG_INK;
        ctx.lineWidth = Math.max(3.5, Math.round(w / 135));
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        hasStroke = false;
    }

    function clearCanvas() {
        fitCanvas();
        showError('');
    }

    /** Recolor dark pixels to blue ink (matches saved PNG processing on server). */
    function blueifySignatureCanvas(sourceCanvas) {
        var sctx = sourceCanvas.getContext('2d');
        var w = sourceCanvas.width;
        var h = sourceCanvas.height;
        if (!w || !h) { return; }
        var imgData = sctx.getImageData(0, 0, w, h);
        var data = imgData.data;
        for (var i = 0; i < data.length; i += 4) {
            var r = data[i];
            var g = data[i + 1];
            var b = data[i + 2];
            var a = data[i + 3];
            if (a > 12 && (r < 248 || g < 248 || b < 248)) {
                data[i] = 37;
                data[i + 1] = 99;
                data[i + 2] = 235;
                data[i + 3] = a < 230 ? Math.min(255, a + 40) : a;
            }
        }
        sctx.putImageData(imgData, 0, 0);
    }

    /** Crop empty canvas margins so previews and PDFs show the stroke at full width. */
    function trimCanvasToDataUrl(sourceCanvas) {
        var sctx = sourceCanvas.getContext('2d');
        var w = sourceCanvas.width;
        var h = sourceCanvas.height;
        if (!w || !h) {
            return sourceCanvas.toDataURL('image/png');
        }
        var imgData = sctx.getImageData(0, 0, w, h);
        var data = imgData.data;
        var minX = w;
        var minY = h;
        var maxX = -1;
        var maxY = -1;
        for (var y = 0; y < h; y++) {
            for (var x = 0; x < w; x++) {
                var i = (y * w + x) * 4;
                if (data[i] < 248 || data[i + 1] < 248 || data[i + 2] < 248) {
                    if (x < minX) { minX = x; }
                    if (x > maxX) { maxX = x; }
                    if (y < minY) { minY = y; }
                    if (y > maxY) { maxY = y; }
                }
            }
        }
        if (maxX < minX || maxY < minY) {
            return sourceCanvas.toDataURL('image/png');
        }
        var pad = Math.max(6, Math.round(Math.max(maxX - minX, maxY - minY) * 0.04));
        minX = Math.max(0, minX - pad);
        minY = Math.max(0, minY - pad);
        maxX = Math.min(w - 1, maxX + pad);
        maxY = Math.min(h - 1, maxY + pad);
        var cw = maxX - minX + 1;
        var ch = maxY - minY + 1;
        var out = document.createElement('canvas');
        out.width = cw;
        out.height = ch;
        var octx = out.getContext('2d');
        octx.clearRect(0, 0, cw, ch);
        octx.drawImage(sourceCanvas, minX, minY, cw, ch, 0, 0, cw, ch);
        blueifySignatureCanvas(out);
        return out.toDataURL('image/png');
    }

    function trimDataUrlForDisplay(dataUrl, done) {
        if (!dataUrl || dataUrl.indexOf('data:image/') !== 0) {
            done(dataUrl || '');
            return;
        }
        var img = new Image();
        img.onload = function () {
            var c = document.createElement('canvas');
            c.width = img.naturalWidth || img.width;
            c.height = img.naturalHeight || img.height;
            var ictx = c.getContext('2d');
            ictx.clearRect(0, 0, c.width, c.height);
            ictx.drawImage(img, 0, 0);
            done(trimCanvasToDataUrl(c));
        };
        img.onerror = function () { done(dataUrl); };
        img.src = dataUrl;
    }

    function pointerPos(e) {
        var rect = canvas.getBoundingClientRect();
        var scaleX = canvas.width / rect.width;
        var scaleY = canvas.height / rect.height;
        var clientX = e.clientX;
        var clientY = e.clientY;
        if (e.touches && e.touches.length) {
            clientX = e.touches[0].clientX;
            clientY = e.touches[0].clientY;
        }
        return {
            x: (clientX - rect.left) * scaleX,
            y: (clientY - rect.top) * scaleY
        };
    }

    function startDraw(e) {
        e.preventDefault();
        drawing = true;
        var p = pointerPos(e);
        ctx.beginPath();
        ctx.moveTo(p.x, p.y);
    }

    function moveDraw(e) {
        if (!drawing) { return; }
        e.preventDefault();
        var p = pointerPos(e);
        ctx.lineTo(p.x, p.y);
        ctx.stroke();
        hasStroke = true;
    }

    function endDraw(e) {
        if (!drawing) { return; }
        e.preventDefault();
        drawing = false;
    }

    canvas.addEventListener('mousedown', startDraw);
    canvas.addEventListener('mousemove', moveDraw);
    canvas.addEventListener('mouseup', endDraw);
    canvas.addEventListener('mouseleave', endDraw);
    canvas.addEventListener('touchstart', startDraw, { passive: false });
    canvas.addEventListener('touchmove', moveDraw, { passive: false });
    canvas.addEventListener('touchend', endDraw, { passive: false });

    function setPreview(role, dataUrl) {
        document.querySelectorAll('[data-adm-sig-preview="' + role + '"]').forEach(function (el) {
            if (dataUrl) {
                trimDataUrlForDisplay(dataUrl, function (trimmed) {
                    el.innerHTML = '<img class="sif-signature-img" src="' + trimmed.replace(/"/g, '&quot;') + '" alt="Signature">';
                    el.classList.add('has-sig');
                });
            } else {
                el.innerHTML = '<span class="adm-sig-preview-empty">—</span>';
                el.classList.remove('has-sig');
            }
        });
        document.querySelectorAll('[data-adm-sig-open="' + role + '"]').forEach(function (btn) {
            var has = !!dataUrl;
            btn.textContent = has ? 'View / Replace' : 'Add signature';
            btn.classList.remove('btn-primary', 'btn-outline-primary', 'btn-success');
            if (btn.classList.contains('adm-sig-action-btn')) {
                btn.classList.toggle('is-saved', has);
            } else if (has) {
                btn.classList.add('btn-success');
            } else {
                btn.classList.add('btn-outline-primary');
            }
        });
        var card = document.querySelector('[data-adm-sig-card="' + role + '"]');
        if (card) {
            var thumb = card.querySelector('.adm-sig-card__thumb');
            if (thumb) {
                if (dataUrl) {
                    trimDataUrlForDisplay(dataUrl, function (trimmed) {
                        thumb.innerHTML = '<img class="sif-signature-img" src="' + trimmed.replace(/"/g, '&quot;') + '" alt="">';
                    });
                    card.classList.add('is-done');
                } else {
                    thumb.innerHTML = '<span class="text-muted small">Not saved</span>';
                    card.classList.remove('is-done');
                }
            }
            var badge = card.querySelector('.adm-sig-card__status');
            if (badge) {
                badge.textContent = dataUrl ? 'Saved' : 'Pending';
                badge.className = 'badge adm-sig-card__status ' + (dataUrl ? 'bg-success' : 'bg-secondary');
            }
        }
        var prog = document.getElementById('adm-sig-progress-text');
        if (prog && window.__admSigFilledCount !== undefined) {
            prog.textContent = window.__admSigFilledCount + ' / 3 signatures saved';
        }
    }

    function updateLastUpdated(display) {
        var el = document.getElementById('adm-draft-last-updated');
        if (!el || !display) { return; }
        el.innerHTML = '<i class="fas fa-clock me-1" aria-hidden="true"></i> Last updated: ' +
            display + ' <span class="text-muted">(signatures)</span>';
    }

    function afterSignatureSaved(data) {
        if (data.hv_parent_sign) {
            setPreview(data.role, data.data_url || '');
            closeModal();
            return;
        }
        window.__admSigFilledCount = data.filled_count;
        applyAllSignatures(data.signatures || {});
        if (data.signatures_updated_display) {
            updateLastUpdated(data.signatures_updated_display);
        } else if (data.draft_updated_display) {
            updateLastUpdated(data.draft_updated_display);
        }
        closeModal();
    }

    function applyAllSignatures(sigMap) {
        ['father', 'mother', 'student'].forEach(function (r) {
            setPreview(r, (sigMap && sigMap[r]) || '');
        });
    }

    function openModal(role, existingUrl) {
        currentRole = role;
        showError('');
        titleEl.textContent = roleLabel(role);
        modal.hidden = false;
        modal.setAttribute('aria-hidden', 'false');
        document.body.classList.add('adm-sig-modal-open');
        if (existingUrl) {
            existingWrap.hidden = false;
            drawWrap.hidden = true;
            trimDataUrlForDisplay(existingUrl, function (trimmed) {
                existingImg.src = trimmed;
            });
        } else {
            existingWrap.hidden = true;
            drawWrap.hidden = false;
            requestAnimationFrame(function () {
                clearCanvas();
            });
        }
    }

    function showDrawArea() {
        existingWrap.hidden = true;
        drawWrap.hidden = false;
        requestAnimationFrame(function () {
            clearCanvas();
        });
    }

    function closeModal() {
        modal.hidden = true;
        modal.setAttribute('aria-hidden', 'true');
        document.body.classList.remove('adm-sig-modal-open');
        currentRole = '';
        showError('');
    }

    function postSignature(action, imageData) {
        var fd = new FormData();
        fd.append('action', action);
        var sectionKey = sifSectionKey;
        if (!sectionKey) {
            var skEl = document.querySelector('form input[name="section_key"]');
            if (skEl && skEl.value) { sectionKey = skEl.value; }
        }
        if (sectionKey) {
            fd.append('section_key', sectionKey);
        }
        if (currentRole && currentRole.indexOf('|') >= 0) {
            var bits = currentRole.split('|');
            var who = (bits[bits.length - 1] || '').toLowerCase();
            if (who.indexOf('moth') >= 0) { who = 'mother'; }
            else { who = 'father'; }
            fd.append('field_key', bits[0]);
            fd.append('role', who);
            fd.append('composite_role', bits[0] + '|' + who);
        } else {
            fd.append('role', currentRole);
        }
        if (imageData) { fd.append('image_data', imageData); }
        btnSave.disabled = true;
        if (btnRemove) { btnRemove.disabled = true; }
        return fetch(saveUrl, {
            method: 'POST',
            credentials: 'same-origin',
            headers: { 'X-CSRFToken': getCsrf() },
            body: fd
        }).then(function (res) {
            return res.json().then(function (data) {
                if (!res.ok || !data.ok) {
                    throw new Error((data && data.error) || 'Could not save signature.');
                }
                return data;
            });
        }).finally(function () {
            btnSave.disabled = false;
            if (btnRemove) { btnRemove.disabled = false; }
        });
    }

    document.querySelectorAll('[data-adm-sig-open]').forEach(function (btn) {
        btn.addEventListener('click', function () {
            var role = btn.getAttribute('data-adm-sig-open');
            var hvSec = btn.getAttribute('data-hv-section');
            if (hvSec) { sifSectionKey = hvSec; }
            var prev = document.querySelector('[data-adm-sig-preview="' + role + '"] img');
            openModal(role, prev ? prev.src : '');
        });
    });

    modal.querySelectorAll('[data-adm-sig-close]').forEach(function (el) {
        el.addEventListener('click', closeModal);
    });

    if (btnReplace) {
        btnReplace.addEventListener('click', showDrawArea);
    }

    if (btnClear) {
        btnClear.addEventListener('click', clearCanvas);
    }

    if (btnRemove) {
        btnRemove.addEventListener('click', function () {
            if (!currentRole || !confirm('Remove this saved signature?')) { return; }
            showError('');
            postSignature('clear', '')
                .then(function (data) {
                    afterSignatureSaved(data);
                })
                .catch(function (err) {
                    showError(err.message || 'Remove failed.');
                });
        });
    }

    if (btnSave) {
        btnSave.addEventListener('click', function () {
            if (!currentRole) { return; }
            if (!hasStroke) {
                showError('Please draw your signature before saving.');
                return;
            }
            showError('');
            var dataUrl = trimCanvasToDataUrl(canvas);
            postSignature('save', dataUrl)
                .then(afterSignatureSaved)
                .catch(function (err) {
                    showError(err.message || 'Save failed.');
                });
        });
    }

    window.addEventListener('resize', function () {
        if (!modal.hidden && drawWrap && !drawWrap.hidden) {
            requestAnimationFrame(clearCanvas);
        }
    });

    var initial = document.getElementById('adm-sig-initial-json');
    if (initial && initial.textContent) {
        try {
            var sigs = JSON.parse(initial.textContent);
            window.__admSigFilledCount = Object.keys(sigs).filter(function (k) { return sigs[k]; }).length;
            applyAllSignatures(sigs);
        } catch (e) { /* ignore */ }
    }
})();
