(function () {
    var saveUrl = '{{ photo_save_url|escapejs }}';
    if (!saveUrl) { return; }

    var MAX_BYTES = 102400;
    var MAX_BYTES_LABEL = '100 KB';
    var PHOTO_SIZE_ERROR = 'Photo must be ' + MAX_BYTES_LABEL + ' or smaller. Choose a smaller file — files over ' + MAX_BYTES_LABEL + ' are not accepted.';
    var TARGET_W = 413;
    var TARGET_H = 531;
    var errBannerId = 'adm-photo-upload-error';

    function getCsrf() {
        var m = document.cookie.match(/csrftoken=([^;]+)/);
        return m ? decodeURIComponent(m[1]) : '';
    }

    function showGlobalError(msg) {
        var el = document.getElementById(errBannerId);
        if (!el) {
            el = document.createElement('p');
            el.id = errBannerId;
            el.className = 'text-danger small px-3 mb-2';
            el.setAttribute('role', 'alert');
            var anchor = document.querySelector('.adm-photo-page7-section') ||
                document.querySelector('.admission-photo-strip');
            if (anchor && anchor.parentNode) {
                anchor.parentNode.insertBefore(el, anchor);
            }
        }
        el.textContent = msg || '';
        el.hidden = !msg;
    }

    function dataUrlByteSize(dataUrl) {
        var comma = dataUrl.indexOf(',');
        if (comma < 0) { return dataUrl.length; }
        var b64 = dataUrl.slice(comma + 1).replace(/\s/g, '');
        return Math.floor((b64.length * 3) / 4);
    }

    function compressImageFile(file, done) {
        if (!file) {
            done(null, 'No file selected.');
            return;
        }
        if (file.size > MAX_BYTES) {
            done(null, PHOTO_SIZE_ERROR);
            return;
        }
        var isImage = (file.type && file.type.indexOf('image/') === 0) ||
            /\.(jpe?g|png|gif|webp|bmp|heic|heif|tif?f)$/i.test(file.name || '');
        if (!isImage) {
            done(null, 'Upload an image file only (max ' + MAX_BYTES_LABEL + ').');
            return;
        }
        var reader = new FileReader();
        reader.onload = function () {
            var img = new Image();
            img.onload = function () {
                var canvas = document.createElement('canvas');
                canvas.width = TARGET_W;
                canvas.height = TARGET_H;
                var ctx = canvas.getContext('2d');
                ctx.fillStyle = '#ffffff';
                ctx.fillRect(0, 0, TARGET_W, TARGET_H);
                var scale = Math.min(TARGET_W / img.width, TARGET_H / img.height);
                var dw = Math.max(1, Math.round(img.width * scale));
                var dh = Math.max(1, Math.round(img.height * scale));
                var dx = Math.floor((TARGET_W - dw) / 2);
                var dy = Math.floor((TARGET_H - dh) / 2);
                ctx.drawImage(img, dx, dy, dw, dh);
                var quality = 0.92;
                var dataUrl = '';
                while (quality >= 0.2) {
                    dataUrl = canvas.toDataURL('image/jpeg', quality);
                    if (dataUrlByteSize(dataUrl) <= MAX_BYTES) {
                        done(dataUrl, null);
                        return;
                    }
                    quality -= 0.06;
                }
                done(null, PHOTO_SIZE_ERROR);
            };
            img.onerror = function () {
                done(null, 'Could not read image. Try another file.');
            };
            img.src = reader.result;
        };
        reader.onerror = function () {
            done(null, 'Could not read file.');
        };
        reader.readAsDataURL(file);
    }

    function setPhotoPreview(role, dataUrl) {
        document.querySelectorAll('[data-adm-photo-preview="' + role + '"]').forEach(function (frame) {
            if (dataUrl) {
                frame.innerHTML = '<img src="' + dataUrl.replace(/"/g, '&quot;') + '" alt="Passport photo">';
                frame.classList.add('has-photo');
            } else {
                var label = role.charAt(0).toUpperCase() + role.slice(1);
                frame.innerHTML = '<span class="adm-photo-placeholder">' + label +
                    '<span class="sif-photo-hint">Affix passport-size photograph<br>3.5 × 4.5 cm</span></span>';
                frame.classList.remove('has-photo');
            }
        });
        document.querySelectorAll('[data-adm-photo-card-thumb="' + role + '"]').forEach(function (thumb) {
            if (dataUrl) {
                thumb.innerHTML = '<img src="' + dataUrl.replace(/"/g, '&quot;') + '" alt="">';
            } else {
                thumb.innerHTML = '<span class="text-muted small">No photo</span>';
            }
        });
        document.querySelectorAll('[data-adm-photo-open="' + role + '"]').forEach(function (btn) {
            var has = !!dataUrl;
            btn.textContent = has ? 'Replace photo' : 'Upload photo';
            btn.classList.toggle('is-saved', has);
        });
        var card = document.querySelector('[data-adm-photo-card="' + role + '"]');
        if (card) {
            card.classList.toggle('is-done', !!dataUrl);
            var badge = card.querySelector('.adm-photo-card__status');
            if (badge) {
                badge.textContent = dataUrl ? 'Saved' : 'Pending';
                badge.className = 'badge adm-photo-card__status ' + (dataUrl ? 'bg-success' : 'bg-secondary');
            }
            var removeBtn = card.querySelector('[data-adm-photo-remove="' + role + '"]');
            if (dataUrl && !removeBtn) {
                removeBtn = document.createElement('button');
                removeBtn.type = 'button';
                removeBtn.className = 'btn btn-sm btn-link text-danger px-0 mt-1';
                removeBtn.setAttribute('data-adm-photo-remove', role);
                removeBtn.textContent = 'Remove';
                removeBtn.addEventListener('click', function () { clearPhoto(role); });
                card.appendChild(removeBtn);
            } else if (!dataUrl && removeBtn) {
                removeBtn.remove();
            }
        }
    }

    function updateProgress(count) {
        var el = document.getElementById('adm-photo-progress-text');
        if (el) {
            el.textContent = (count || 0) + ' / 3 photos saved';
        }
    }

    function applyAllPhotos(map) {
        ['father', 'mother', 'student'].forEach(function (r) {
            setPhotoPreview(r, (map && map[r]) || '');
        });
    }

    function postPhoto(action, role, imageData) {
        var fd = new FormData();
        fd.append('action', action);
        fd.append('role', role);
        if (imageData) { fd.append('image_data', imageData); }
        return fetch(saveUrl, {
            method: 'POST',
            credentials: 'same-origin',
            headers: { 'X-CSRFToken': getCsrf() },
            body: fd
        }).then(function (res) {
            return res.json().then(function (data) {
                if (!res.ok || !data.ok) {
                    throw new Error((data && data.error) || 'Could not save photo.');
                }
                return data;
            });
        });
    }

    function afterPhotoSaved(data) {
        applyAllPhotos(data.photos || {});
        updateProgress(data.filled_count || 0);
        showGlobalError('');
        var el = document.getElementById('adm-draft-last-updated');
        if (el && data.photos_updated_display) {
            el.innerHTML = '<i class="fas fa-clock me-1" aria-hidden="true"></i> Last updated: ' +
                data.photos_updated_display + ' <span class="text-muted">(photos)</span>';
        }
    }

    function clearPhoto(role) {
        if (!confirm('Remove this passport photo?')) { return; }
        showGlobalError('');
        postPhoto('clear', role, '')
            .then(afterPhotoSaved)
            .catch(function (err) {
                showGlobalError(err.message || 'Remove failed.');
            });
    }

    document.querySelectorAll('[data-adm-photo-open]').forEach(function (btn) {
        btn.addEventListener('click', function () {
            var role = btn.getAttribute('data-adm-photo-open');
            var input = document.querySelector('[data-adm-photo-input="' + role + '"]');
            if (input) { input.click(); }
        });
    });

    document.querySelectorAll('[data-adm-photo-input]').forEach(function (input) {
        input.addEventListener('change', function () {
            var role = input.getAttribute('data-adm-photo-input');
            var file = input.files && input.files[0];
            input.value = '';
            if (!file || !role) { return; }
            showGlobalError('');
            compressImageFile(file, function (dataUrl, err) {
                if (err) {
                    showGlobalError(err);
                    return;
                }
                postPhoto('save', role, dataUrl)
                    .then(afterPhotoSaved)
                    .catch(function (e) {
                        showGlobalError(e.message || 'Upload failed.');
                    });
            });
        });
    });

    document.querySelectorAll('[data-adm-photo-remove]').forEach(function (btn) {
        btn.addEventListener('click', function () {
            clearPhoto(btn.getAttribute('data-adm-photo-remove'));
        });
    });

    var initial = document.getElementById('adm-photo-initial-json');
    if (initial && initial.textContent) {
        try {
            var photos = JSON.parse(initial.textContent);
            var count = Object.keys(photos).filter(function (k) { return photos[k]; }).length;
            applyAllPhotos(photos);
            updateProgress(count);
        } catch (e) { /* ignore */ }
    }
})();
