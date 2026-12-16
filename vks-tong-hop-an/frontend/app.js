/**
 * HỆ THỐNG TỔNG HỢP & GIÁM SÁT TIẾN ĐỘ ÁN HÌNH SỰ - FRONTEND CONTROLLER
 * Viện kiểm sát nhân dân Thành phố Hồ Chí Minh
 */

document.addEventListener("DOMContentLoaded", () => {
    // Elements - File Tổng Cố định
    const txtFixedMaster = document.getElementById("txtFixedMaster");
    const btnBrowseFixedMaster = document.getElementById("btnBrowseFixedMaster");
    const btnClearFixedMaster = document.getElementById("btnClearFixedMaster");
    const badgeFixedMasterStatus = document.getElementById("badgeFixedMasterStatus");

    // Elements - Bước 1
    const txtFolderPath = document.getElementById("txtFolderPath");
    const btnBrowseFolder = document.getElementById("btnBrowseFolder");
    const btnBrowseUnitFiles = document.getElementById("btnBrowseUnitFiles");
    const btnClearFolderPath = document.getElementById("btnClearFolderPath");
    const boxSelectedUnitFiles = document.getElementById("boxSelectedUnitFiles");
    const lblSelectedFilesCount = document.getElementById("lblSelectedFilesCount");
    const chipSelectedList = document.getElementById("chipSelectedList");
    const badgeInputMode = document.getElementById("badgeInputMode");

    const grpExistingMasterStep1 = document.getElementById("grpExistingMasterStep1");
    const rowStep1FileTong = document.getElementById("rowStep1FileTong");
    const txtExistingMaster = document.getElementById("txtExistingMaster");
    const btnBrowseExistingMaster = document.getElementById("btnBrowseExistingMaster");
    const btnClearExistingMaster = document.getElementById("btnClearExistingMaster");
    const spnDays = document.getElementById("spnDays");
    const btnRunStep1 = document.getElementById("btnRunStep1");
    const loadingStep1 = document.getElementById("loadingStep1");
    const resultStep1 = document.getElementById("resultStep1");
    const badgeStep1 = document.getElementById("badgeStep1");

    const boxAppendStats = document.getElementById("boxAppendStats");
    const resExistingCases = document.getElementById("resExistingCases");
    const resNewAdded = document.getElementById("resNewAdded");
    const resSkippedDupes = document.getElementById("resSkippedDupes");
    const lblTotalCases = document.getElementById("lblTotalCases");

    const resTotalFiles = document.getElementById("resTotalFiles");
    const resTotalCases = document.getElementById("resTotalCases");
    const resFilteredCases = document.getElementById("resFilteredCases");
    const pathFileTong = document.getElementById("pathFileTong");
    const pathFileKt = document.getElementById("pathFileKt");
    const timeStep1 = document.getElementById("timeStep1");

    // Elements - Bước 2
    const grpFileTongStep2 = document.getElementById("grpFileTongStep2");
    const txtFileTong = document.getElementById("txtFileTong");
    const btnBrowseFileTong = document.getElementById("btnBrowseFileTong");
    const txtFileKt = document.getElementById("txtFileKt");
    const btnBrowseFileKt = document.getElementById("btnBrowseFileKt");
    const selPosterTemplate = document.getElementById("selPosterTemplate");
    const txtPosterDate = document.getElementById("txtPosterDate");
    const btnRunStep2 = document.getElementById("btnRunStep2");
    const loadingStep2 = document.getElementById("loadingStep2");
    const resultStep2 = document.getElementById("resultStep2");

    const kpiTotal = document.getElementById("kpiTotal");
    const kpiKt = document.getElementById("kpiKt");
    const kpiErrors = document.getElementById("kpiErrors");
    const kpiRate = document.getElementById("kpiRate");
    const unitRankingSection = document.getElementById("unitRankingSection");
    const unitTagsContainer = document.getElementById("unitTagsContainer");
    const pathFileMaster = document.getElementById("pathFileMaster");
    const btnOpenMasterFile = document.getElementById("btnOpenMasterFile");
    const rowFilePoster = document.getElementById("rowFilePoster");
    const pathFilePoster = document.getElementById("pathFilePoster");
    const btnOpenPosterFile = document.getElementById("btnOpenPosterFile");
    const rowFixedSync = document.getElementById("rowFixedSync");
    const txtFixedSyncInfo = document.getElementById("txtFixedSyncInfo");
    const boxPosterPreview = document.getElementById("boxPosterPreview");
    const imgPosterPreview = document.getElementById("imgPosterPreview");
    const boxWebPivotTabs = document.getElementById("boxWebPivotTabs");
    const tabBtnTheoDoi = document.getElementById("tabBtnTheoDoi");
    const tabBtnPhanTich = document.getElementById("tabBtnPhanTich");
    const tabPaneTheoDoi = document.getElementById("tabPaneTheoDoi");
    const tabPanePhanTich = document.getElementById("tabPanePhanTich");
    const timeStep2 = document.getElementById("timeStep2");

    // Status & Navigation
    const backendStatusText = document.getElementById("backendStatusText");
    const stepIndicator1 = document.getElementById("stepIndicator1");
    const stepIndicator2 = document.getElementById("stepIndicator2");
    const btnQuickOpenFolder = document.getElementById("btnQuickOpenFolder");
    const btnFooterOpenFolder = document.getElementById("btnFooterOpenFolder");
    const toastContainer = document.getElementById("toastContainer");

    let currentWorkingDir = "";

    // 1. Kiểm tra trạng thái Backend
    async function checkBackendConnection() {
        try {
            const res = await fetch("/api/ping");
            if (res.ok) {
                const data = await res.json();
                backendStatusText.textContent = "Backend nhúng: Sẵn sàng (Offline)";
            } else {
                backendStatusText.textContent = "Backend: Phản hồi bất thường";
            }
        } catch (err) {
            backendStatusText.textContent = "Backend: Mất kết nối!";
            showToast("error", "Lỗi kết nối", "Không thể kết nối với Backend máy chủ nội bộ.");
        }
    }
    checkBackendConnection();

    function updateFixedMasterBadge(pathVal) {
        const active = Boolean(pathVal && pathVal.trim());
        if (active) {
            badgeFixedMasterStatus.textContent = "✅ Đang bật (Tự Backup + RefreshAll — Giao diện gọn)";
            badgeFixedMasterStatus.style.background = "#DCFCE7";
            badgeFixedMasterStatus.style.color = "#166534";
            btnClearFixedMaster.style.display = "inline-block";
            if (grpExistingMasterStep1) grpExistingMasterStep1.style.display = "none";
            if (grpFileTongStep2) grpFileTongStep2.style.display = "none";
        } else {
            badgeFixedMasterStatus.textContent = "Chưa thiết lập (Dùng File Tổng thủ công)";
            badgeFixedMasterStatus.style.background = "#DBEAFE";
            badgeFixedMasterStatus.style.color = "#1E40AF";
            btnClearFixedMaster.style.display = "none";
            if (grpExistingMasterStep1) grpExistingMasterStep1.style.display = "block";
            if (grpFileTongStep2) grpFileTongStep2.style.display = "block";
        }
    }

    async function loadSavedConfig() {
        try {
            const res = await fetch("/api/config");
            if (res.ok) {
                const data = await res.json();
                const fp = (data.config && data.config.fixed_master_path) || "";
                txtFixedMaster.value = fp;
                updateFixedMasterBadge(fp);
            }
        } catch (err) { /* ignore */ }
    }
    loadSavedConfig();

    async function saveFixedMasterConfig(fp) {
        try {
            await fetch("/api/config", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ fixed_master_path: fp })
            });
            updateFixedMasterBadge(fp);
        } catch (err) { /* ignore */ }
    }

    btnBrowseFixedMaster.addEventListener("click", async () => {
        try {
            btnBrowseFixedMaster.disabled = true;
            const res = await fetch("/api/browse-file", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    title: "Chọn File Tổng Cố định (ví dụ 11082026.xlsx)",
                    current_path: txtFixedMaster.value
                })
            });
            const data = await res.json();
            if (data.success && data.path) {
                txtFixedMaster.value = data.path;
                await saveFixedMasterConfig(data.path);
                showToast("success", "Đã lưu File Tổng cố định", "Các lần sau chỉ cần đưa dữ liệu mới vào, không cần chọn lại File Tổng!");
            }
        } finally {
            btnBrowseFixedMaster.disabled = false;
        }
    });

    btnClearFixedMaster.addEventListener("click", async () => {
        txtFixedMaster.value = "";
        await saveFixedMasterConfig("");
    });

    // 2. Hệ thống Toast thông báo
    function showToast(type, title, message, duration = 5000) {
        const toast = document.createElement("div");
        toast.className = `toast ${type}`;

        const icons = {
            success: "✅",
            error: "❌",
            warning: "⚠️"
        };

        toast.innerHTML = `
            <span class="toast-icon">${icons[type] || "ℹ️"}</span>
            <div class="toast-body">
                <div class="toast-title">${title}</div>
                <div class="toast-msg">${message}</div>
            </div>
        `;

        toastContainer.appendChild(toast);
        setTimeout(() => {
            toast.style.opacity = "0";
            toast.style.transform = "translateX(100%)";
            toast.style.transition = "all 0.3s ease";
            setTimeout(() => toast.remove(), 300);
        }, duration);
    }

    // Quản lý danh sách file đơn vị được chọn
    let selectedUnitFiles = [];

    function renderSelectedUnitFiles() {
        if (selectedUnitFiles && selectedUnitFiles.length > 0) {
            boxSelectedUnitFiles.style.display = "flex";
            btnClearFolderPath.style.display = "inline-block";
            lblSelectedFilesCount.textContent = `Đã chọn ${selectedUnitFiles.length} file đơn vị`;
            badgeInputMode.textContent = `📄 Đang chọn ${selectedUnitFiles.length} file đơn vị`;
            badgeInputMode.style.background = "#DCFCE7";
            badgeInputMode.style.color = "#166534";

            chipSelectedList.innerHTML = "";
            selectedUnitFiles.forEach((fpath, idx) => {
                const chip = document.createElement("div");
                chip.className = "chip-item";
                const fname = fpath.split(/[\\/]/).pop();
                chip.innerHTML = `
                    <span>📄 ${fname}</span>
                    <span class="chip-remove" title="Bỏ file này">✕</span>
                `;
                chip.querySelector(".chip-remove").addEventListener("click", () => {
                    selectedUnitFiles.splice(idx, 1);
                    if (selectedUnitFiles.length === 0) {
                        txtFolderPath.value = "";
                    } else {
                        txtFolderPath.value = selectedUnitFiles.join("; ");
                    }
                    renderSelectedUnitFiles();
                });
                chipSelectedList.appendChild(chip);
            });
        } else {
            boxSelectedUnitFiles.style.display = "none";
            if (!txtFolderPath.value.trim()) {
                btnClearFolderPath.style.display = "none";
                badgeInputMode.textContent = "📁 Quét cả thư mục HOẶC 📄 Chọn 1 vài đơn vị";
                badgeInputMode.style.background = "#DBEAFE";
                badgeInputMode.style.color = "#1E40AF";
            }
        }
    }

    // 3. Mở hộp thoại chọn thư mục Windows nguyên bản
    btnBrowseFolder.addEventListener("click", async () => {
        try {
            btnBrowseFolder.disabled = true;
            const res = await fetch("/api/browse-folder", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ current_path: txtFolderPath.value.trim() })
            });
            const data = await res.json();
            if (data.success && data.path) {
                selectedUnitFiles = [];
                txtFolderPath.value = data.path;
                currentWorkingDir = data.path;
                renderSelectedUnitFiles();
                btnClearFolderPath.style.display = "inline-block";
                badgeInputMode.textContent = "📁 Đã chọn thư mục đơn vị";
                badgeInputMode.style.background = "#FEF3C7";
                badgeInputMode.style.color = "#92400E";
            }
        } catch (err) {
            showToast("error", "Lỗi", "Không thể mở hộp thoại chọn thư mục.");
        } finally {
            btnBrowseFolder.disabled = false;
        }
    });

    // 3b. Mở hộp thoại chọn 1 hoặc nhiều file đơn vị (giữ Ctrl để chọn nhiều file)
    btnBrowseUnitFiles.addEventListener("click", async () => {
        try {
            btnBrowseUnitFiles.disabled = true;
            const res = await fetch("/api/browse-files", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    title: "Chọn 1 hoặc nhiều file Excel của các đơn vị (giữ Ctrl để chọn nhiều file)",
                    current_path: currentWorkingDir || ""
                })
            });
            const data = await res.json();
            if (data.success && data.paths && data.paths.length > 0) {
                selectedUnitFiles = data.paths;
                txtFolderPath.value = data.paths.join("; ");
                currentWorkingDir = data.paths[0];
                renderSelectedUnitFiles();
            }
        } catch (err) {
            showToast("error", "Lỗi", "Không thể mở hộp thoại chọn file đơn vị.");
        } finally {
            btnBrowseUnitFiles.disabled = false;
        }
    });

    btnClearFolderPath.addEventListener("click", () => {
        selectedUnitFiles = [];
        txtFolderPath.value = "";
        renderSelectedUnitFiles();
    });

    txtFolderPath.addEventListener("input", () => {
        if (!txtFolderPath.value.trim()) {
            selectedUnitFiles = [];
            renderSelectedUnitFiles();
        } else {
            btnClearFolderPath.style.display = "inline-block";
        }
    });

    function getDirectoryFromPath(p) {
        if (!p || typeof p !== "string") return "";
        const clean = p.split(";")[0].trim().replace(/^["']|["']$/g, "");
        if (!clean) return "";
        if (/\.[a-zA-Z0-9]+$/i.test(clean)) {
            const lastSlash = Math.max(clean.lastIndexOf("/"), clean.lastIndexOf("\\"));
            return lastSlash !== -1 ? clean.substring(0, lastSlash) : "";
        }
        return clean;
    }

    // 4. Mở hộp thoại chọn File Tổng cũ để nạp nối tiếp (Tùy chọn)
    btnBrowseExistingMaster.addEventListener("click", async () => {
        try {
            btnBrowseExistingMaster.disabled = true;
            const targetDir = getDirectoryFromPath(currentWorkingDir || txtFolderPath.value);
            const res = await fetch("/api/browse-file", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    title: "Chọn File Tổng cũ đã có (1_FILE_TONG.xlsx) để nạp thêm vụ mới",
                    current_path: targetDir
                })
            });
            const data = await res.json();
            if (data.success && data.path) {
                txtExistingMaster.value = data.path;
                currentWorkingDir = getDirectoryFromPath(data.path);
                btnClearExistingMaster.style.display = "inline-block";
            }
        } catch (err) {
            showToast("error", "Lỗi", "Không thể mở hộp thoại chọn file tổng cũ.");
        } finally {
            btnBrowseExistingMaster.disabled = false;
        }
    });

    btnClearExistingMaster.addEventListener("click", () => {
        txtExistingMaster.value = "";
        btnClearExistingMaster.style.display = "none";
    });

    txtExistingMaster.addEventListener("input", () => {
        btnClearExistingMaster.style.display = txtExistingMaster.value.trim() ? "inline-block" : "none";
    });

    // 5. Mở hộp thoại chọn file Excel Windows nguyên bản (Bước 2)
    btnBrowseFileTong.addEventListener("click", async () => {
        try {
            btnBrowseFileTong.disabled = true;
            const targetDir = getDirectoryFromPath(currentWorkingDir || txtFolderPath.value);
            const res = await fetch("/api/browse-file", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    title: "Chọn file 1_FILE_TONG.xlsx",
                    current_path: targetDir
                })
            });
            const data = await res.json();
            if (data.success && data.path) {
                txtFileTong.value = data.path;
                currentWorkingDir = getDirectoryFromPath(data.path);
            }
        } catch (err) {
            showToast("error", "Lỗi", "Không thể mở hộp thoại chọn file.");
        } finally {
            btnBrowseFileTong.disabled = false;
        }
    });

    btnBrowseFileKt.addEventListener("click", async () => {
        try {
            btnBrowseFileKt.disabled = true;
            const targetDir = getDirectoryFromPath(currentWorkingDir || txtFolderPath.value);
            const res = await fetch("/api/browse-file", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    title: "Chọn file 2_DANH_SACH_CAN_KIEM_TRA.xlsx đã ghi chú",
                    current_path: targetDir
                })
            });
            const data = await res.json();
            if (data.success && data.path) {
                txtFileKt.value = data.path;
                currentWorkingDir = getDirectoryFromPath(data.path);
            }
        } catch (err) {
            showToast("error", "Lỗi", "Không thể mở hộp thoại chọn file.");
        } finally {
            btnBrowseFileKt.disabled = false;
        }
    });

    // 6. NÚT 1: Chạy tổng hợp và lọc vụ án >= 16 ngày (Hỗ trợ nạp nối tiếp thông minh)
    btnRunStep1.addEventListener("click", async () => {
        const folderPath = txtFolderPath.value.trim();
        if (!folderPath && (!selectedUnitFiles || selectedUnitFiles.length === 0)) {
            showToast("warning", "Chưa chọn nguồn dữ liệu", "Vui lòng bấm 'Chọn thư mục' hoặc 'Chọn file đơn vị' để chọn file báo cáo của các đơn vị!");
            txtFolderPath.focus();
            return;
        }

        const existingMaster = txtExistingMaster ? txtExistingMaster.value.trim() : "";
        const days = parseInt(spnDays.value, 10) || 16;

        btnRunStep1.disabled = true;
        loadingStep1.style.display = "flex";
        resultStep1.style.display = "none";

        try {
            const res = await fetch("/api/step1", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    folder_path: folderPath,
                    file_paths: selectedUnitFiles,
                    check_days: days,
                    existing_master: existingMaster,
                    fixed_master_path: txtFixedMaster.value.trim()
                })
            });

            const data = await res.json();

            if (res.ok && data.success) {
                currentWorkingDir = data.output_dir;

                // Hiển thị kết quả thống kê
                resTotalFiles.textContent = data.total_files;
                resTotalCases.textContent = Number(data.total_cases).toLocaleString("vi-VN");
                resFilteredCases.textContent = Number(data.cases_filtered).toLocaleString("vi-VN");
                if (rowStep1FileTong) {
                    rowStep1FileTong.style.display = txtFixedMaster.value.trim() ? "none" : "flex";
                }
                pathFileTong.textContent = data.file_tong;
                pathFileKt.textContent = data.file_kt;
                timeStep1.textContent = new Date().toLocaleTimeString("vi-VN");

                if (data.mode === "append") {
                    boxAppendStats.style.display = "flex";
                    resExistingCases.textContent = Number(data.total_existing).toLocaleString("vi-VN");
                    resNewAdded.textContent = "+" + Number(data.new_added).toLocaleString("vi-VN");
                    resSkippedDupes.textContent = Number(data.skipped_duplicates).toLocaleString("vi-VN");
                    badgeStep1.textContent = "🔄 NẠP NỐI TIẾP THÀNH CÔNG";
                    lblTotalCases.textContent = "Tổng vụ trong File Tổng mới";

                    showToast(
                        "success",
                        "Nạp nối tiếp thành công!",
                        `Đã bảo lưu ${data.total_existing} vụ cũ, cập nhật ${data.updated_cases || data.skipped_duplicates} vụ và nạp thêm ${data.new_added} vụ mới vào File Tổng. Lọc ${data.cases_filtered} vụ án từ ${days} ngày trở lên!`
                    );
                } else {
                    boxAppendStats.style.display = "none";
                    badgeStep1.textContent = "✅ TỔNG HỢP THÀNH CÔNG";
                    lblTotalCases.textContent = "Tổng số vụ án gộp";

                    showToast(
                        "success",
                        "Tổng hợp hoàn tất!",
                        `Đã gộp ${data.total_files} file (${data.total_cases} vụ) và tách ${data.cases_filtered} vụ án từ ${days} ngày trở lên!`
                    );
                }

                resultStep1.style.display = "flex";

                // Tự động điền dữ liệu sang Bước 2
                txtFileTong.value = data.file_tong;
                txtFileKt.value = data.file_kt;
                stepIndicator2.classList.add("active");
            } else {
                showToast("error", "Không thể tổng hợp", data.message || data.error || "Có lỗi xảy ra khi xử lý file.");
            }
        } catch (err) {
            showToast("error", "Lỗi kết nối", "Không thể gửi yêu cầu xử lý đến Backend.");
        } finally {
            btnRunStep1.disabled = false;
            loadingStep1.style.display = "none";
        }
    });

    // 6. NÚT 2: Cập nhật kết quả và xuất Báo cáo Infographic + Poster PNG
    btnRunStep2.addEventListener("click", async () => {
        const fileTong = txtFileTong.value.trim();
        const fileKt = txtFileKt.value.trim();
        const fixedMaster = txtFixedMaster.value.trim();
        const posterDate = txtPosterDate ? txtPosterDate.value.trim() : "";

        if ((!fileTong && !fixedMaster) || !fileKt) {
            showToast("warning", "Thiếu file", "Vui lòng chọn File Danh sách kiểm tra đã ghi chú (và File Tổng hoặc File Tổng cố định)!");
            return;
        }

        btnRunStep2.disabled = true;
        loadingStep2.style.display = "flex";
        resultStep2.style.display = "none";

        try {
            const res = await fetch("/api/step2", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    file_tong: fileTong,
                    file_kt: fileKt,
                    fixed_master_path: fixedMaster,
                    poster_date: posterDate,
                    template_id: selPosterTemplate ? Number(selPosterTemplate.value || 1) : 1
                })
            });

            const data = await res.json();

            if (res.ok && data.success) {
                currentWorkingDir = data.output_dir;

                // Hiển thị 4 thẻ KPI
                kpiTotal.textContent = Number(data.total_cases).toLocaleString("vi-VN");
                kpiKt.textContent = Number(data.total_checked).toLocaleString("vi-VN");
                kpiErrors.textContent = Number(data.total_errors).toLocaleString("vi-VN");
                kpiRate.textContent = data.error_rate;

                pathFileMaster.textContent = data.file_master;
                if (data.poster_path) {
                    rowFilePoster.style.display = "flex";
                    pathFilePoster.textContent = data.poster_path;
                    boxPosterPreview.style.display = "block";
                    imgPosterPreview.src = `/api/poster-image?path=${encodeURIComponent(data.poster_path)}&t=${Date.now()}`;
                } else {
                    rowFilePoster.style.display = "none";
                    boxPosterPreview.style.display = "none";
                }
                if (data.fixed_sync && !data.fixed_sync.error) {
                    rowFixedSync.style.display = "flex";
                    txtFixedSyncInfo.textContent = `Đã Backup + Cập nhật ${data.fixed_sync.updated_count || 0} vụ, thêm ${data.fixed_sync.appended_count || 0} vụ & RefreshAll toàn bộ PivotTable.`;
                } else {
                    rowFixedSync.style.display = "none";
                }
                renderWebPivotAndAnalysis(data.bang_theo_doi_rows || [], data.phan_tich_rows || []);
                timeStep2.textContent = new Date().toLocaleTimeString("vi-VN");

                // Hiển thị danh sách xếp hạng đơn vị vi phạm (nếu có)
                if (data.top_units && data.top_units.length > 0) {
                    unitTagsContainer.innerHTML = "";
                    data.top_units.forEach(u => {
                        const pill = document.createElement("span");
                        pill.className = "unit-pill";
                        pill.textContent = `${u["ĐƠN VỊ"]}: ${u["SỐ VỤ LỖI"]} vụ`;
                        unitTagsContainer.appendChild(pill);
                    });
                    unitRankingSection.style.display = "block";
                } else {
                    unitRankingSection.style.display = "none";
                }

                resultStep2.style.display = "flex";

                showToast(
                    "success",
                    "Xuất báo cáo thành công!",
                    `Đã tạo Báo cáo Infographic với ${data.total_errors} vụ phát hiện vi phạm/chậm tiến độ.`
                );
            } else {
                showToast("error", "Lỗi cập nhật", data.message || data.error || "Không thể cập nhật hoặc xuất báo cáo.");
            }
        } catch (err) {
            showToast("error", "Lỗi kết nối", "Không thể gửi yêu cầu xử lý đến Backend.");
        } finally {
            btnRunStep2.disabled = false;
            loadingStep2.style.display = "none";
        }
    });

    // 7. Mở thư mục kết quả trong Explorer
    async function openWorkingFolder() {
        const target = currentWorkingDir || txtFolderPath.value.trim() || txtFileTong.value.trim();
        if (!target) {
            showToast("warning", "Chưa có thư mục", "Vui lòng thực hiện Bước 1 hoặc chọn thư mục trước khi mở!");
            return;
        }

        try {
            const res = await fetch("/api/open-folder", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ path: target })
            });
            const data = await res.json();
            if (data.success) {
                showToast("success", "Đã mở thư mục", "Đã mở thư mục kết quả trong Windows Explorer.");
            } else {
                showToast("error", "Không thể mở", data.error || "Thư mục không tồn tại.");
            }
        } catch (err) {
            showToast("error", "Lỗi kết nối", "Không thể yêu cầu mở thư mục.");
        }
    }

    function renderWebPivotAndAnalysis(btdRows, ptRows) {
        if ((!btdRows || btdRows.length === 0) && (!ptRows || ptRows.length === 0)) {
            boxWebPivotTabs.style.display = "none";
            return;
        }
        boxWebPivotTabs.style.display = "block";

        // BẢNG THEO DÕI
        let h1 = `<table style="width:100%; border-collapse:collapse; font-size:12px;">
            <thead><tr style="background:#991B1B; color:#fff;">
                <th style="padding:7px; text-align:center;">STT</th>
                <th style="padding:7px; text-align:left;">ĐƠN VỊ</th>
                <th style="padding:7px; text-align:center;">SỐ VỤ LỖI</th>
                <th style="padding:7px; text-align:center;">ĐÃ KIỂM TRA</th>
                <th style="padding:7px; text-align:center;">TỶ LỆ LỖI</th>
                <th style="padding:7px; text-align:left;">LỖI CHỦ YẾU</th>
            </tr></thead><tbody>`;
        if (!btdRows || btdRows.length === 0) {
            h1 += `<tr><td colspan="6" style="padding:12px; text-align:center; color:#16a34a;">Không có vụ án lỗi trong đợt kiểm tra này.</td></tr>`;
        } else {
            btdRows.forEach((r, idx) => {
                const rate = r.checked > 0 ? ((r.errors / r.checked) * 100).toFixed(1) : "0.0";
                h1 += `<tr style="border-bottom:1px solid #e2e8f0;">
                    <td style="padding:6px; text-align:center;">${idx + 1}</td>
                    <td style="padding:6px; font-weight:700;">${r.unit}</td>
                    <td style="padding:6px; text-align:center; color:#dc2626; font-weight:700;">${r.errors}</td>
                    <td style="padding:6px; text-align:center;">${r.checked}</td>
                    <td style="padding:6px; text-align:center;">${rate}%</td>
                    <td style="padding:6px;">${r.top_reason || ""}</td>
                </tr>`;
            });
        }
        h1 += `</tbody></table>`;
        tabPaneTheoDoi.innerHTML = h1;

        // BẢNG PHÂN TÍCH 22 ĐƠN VỊ + 3 TỶ LỆ
        let h2 = `<table style="width:100%; border-collapse:collapse; font-size:12px;">
            <thead><tr style="background:#156082; color:#fff;">
                <th style="padding:6px;">STT</th>
                <th style="padding:6px; text-align:left;">ĐƠN VỊ</th>
                <th style="padding:6px;">LỖI</th>
                <th style="padding:6px;">TẠM ỔN</th>
                <th style="padding:6px;">ĐÃ KT</th>
                <th style="padding:6px;">THỤ LÝ MỚI</th>
                <th style="padding:6px;">LỖI/ĐÃ KT</th>
                <th style="padding:6px;">LỖI/THỤ LÝ</th>
                <th style="padding:6px;">ĐỘ PHỦ KT</th>
            </tr></thead><tbody>`;
        (ptRows || []).forEach(r => {
            h2 += `<tr style="border-bottom:1px solid #e2e8f0;">
                <td style="padding:5px; text-align:center;">${r.stt}</td>
                <td style="padding:5px; font-weight:700;">${r.don_vi}</td>
                <td style="padding:5px; text-align:center; color:${r.loi > 0 ? '#dc2626' : '#334155'}; font-weight:700;">${r.loi}</td>
                <td style="padding:5px; text-align:center;">${r.tam_on}</td>
                <td style="padding:5px; text-align:center; font-weight:600;">${r.da_kt}</td>
                <td style="padding:5px; text-align:center;">${r.tong_thu_ly}</td>
                <td style="padding:5px; text-align:center;">${r.ty_le_loi_kt}%</td>
                <td style="padding:5px; text-align:center;">${r.ty_le_loi_tl}%</td>
                <td style="padding:5px; text-align:center; color:#0284c7; font-weight:600;">${r.ty_le_da_kt}%</td>
            </tr>`;
        });
        h2 += `</tbody></table>`;
        tabPanePhanTich.innerHTML = h2;
    }

    if (tabBtnTheoDoi && tabBtnPhanTich) {
        tabBtnTheoDoi.addEventListener("click", () => {
            tabPaneTheoDoi.style.display = "block";
            tabPanePhanTich.style.display = "none";
            tabBtnTheoDoi.style.background = "#0B2545";
            tabBtnTheoDoi.style.color = "#fff";
            tabBtnPhanTich.style.background = "#f1f5f9";
            tabBtnPhanTich.style.color = "#0B2545";
        });
        tabBtnPhanTich.addEventListener("click", () => {
            tabPaneTheoDoi.style.display = "none";
            tabPanePhanTich.style.display = "block";
            tabBtnPhanTich.style.background = "#0B2545";
            tabBtnPhanTich.style.color = "#fff";
            tabBtnTheoDoi.style.background = "#f1f5f9";
            tabBtnTheoDoi.style.color = "#0B2545";
        });
    }

    async function openTargetFile(filePath) {
        if (!filePath) return;
        await fetch("/api/open-file", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ path: filePath })
        });
    }
    if (btnOpenMasterFile) btnOpenMasterFile.addEventListener("click", () => openTargetFile(pathFileMaster.textContent));
    if (btnOpenPosterFile) btnOpenPosterFile.addEventListener("click", () => openTargetFile(pathFilePoster.textContent));

    btnQuickOpenFolder.addEventListener("click", openWorkingFolder);
    btnFooterOpenFolder.addEventListener("click", openWorkingFolder);
});
