    (() => {
      const grades = [...document.querySelectorAll(".grade")];
      const form = document.getElementById("lookupForm");
      const studentIdInput = document.getElementById("studentId");
      const searchButton = document.getElementById("searchButton");
      const status = document.getElementById("status");
      const results = document.getElementById("results");
      const gradeFiles = new Map();
      const subjectCatalog = new Map();
      let selectedGrade = "";
      let hasDirectoryListing = false;
      let isSearching = false;

      function showStatus(message, isError = false) {
        status.textContent = message;
        status.hidden = !message;
        status.classList.toggle("error", isError);
      }

      function clearResults() {
        results.replaceChildren();
        results.hidden = true;
      }

      function escapeText(value) {
        return String(value ?? "").replace(/\s+/g, " ").trim();
      }

      function fileSubjectName(filename) {
        return filename
          .replace(/\.(xlsx|xls)$/i, "")
          .replace(/\s*[-_ ]*(ket\s*qua|diem|kq)\s*$/i, "")
          .replace(/\s*(?:khoi|lop)\s*(?:10|11|12)\s*$/i, "")
          .replace(/\s+(?:10|11|12)\s*$/i, "")
          .trim();
      }

      function subjectKey(name) {
        return name
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "")
          .replace(/đ/gi, "d")
          .toLocaleLowerCase("vi")
          .replace(/[^a-z0-9]+/g, " ")
          .trim();
      }

      function addFile(grade, filename, source) {
        const subjectName = fileSubjectName(filename);
        const key = subjectKey(subjectName);
        const list = gradeFiles.get(grade) || new Map();
        list.set(key, { filename, subjectName, source });
        gradeFiles.set(grade, list);
        const catalog = subjectCatalog.get(grade) || new Map();
        catalog.set(key, subjectName);
        subjectCatalog.set(grade, catalog);
      }

      function filesForGrade(grade) {
        return [...(gradeFiles.get(grade) || new Map()).values()]
          .sort((a, b) => a.subjectName.localeCompare(b.subjectName, "vi"));
      }

      function showResults(studentId, records, unavailableMessage) {
        const visibleRecords = records.filter((record) =>
          !record.missing &&
          !record.notFound &&
          record.values.some((value) => value.trim() !== "")
        );
        if (!visibleRecords.length && !unavailableMessage) {
          clearResults();
          return;
        }

        const heading = document.createElement("h2");
        heading.className = "results-title";
        heading.append(document.createTextNode(`Kết quả của SBD ${studentId}`));
        const gradeLabel = document.createElement("span");
        gradeLabel.textContent = `Khối ${selectedGrade}`;
        heading.append(gradeLabel);

        const list = document.createElement("div");
        list.className = "subject-list";

        visibleRecords.forEach((record) => {
          const card = document.createElement("article");
          card.className = "subject";
          const title = document.createElement("h3");
          title.className = "subject-name";
          title.textContent = record.subjectName;
          card.append(title);

          const scores = document.createElement("div");
          scores.className = "scores";
          record.values.forEach((value, index) => {
            const score = document.createElement("div");
            score.className = "score";
            const label = document.createElement("span");
            label.className = "score-label";
            label.title = record.labels[index];
            label.textContent = record.labels[index];
            const scoreValue = document.createElement("span");
            scoreValue.className = "score-value";
            scoreValue.textContent = value || "—";
            score.append(label, scoreValue);
            scores.append(score);
          });
          card.append(scores);
          list.append(card);
        });

        if (unavailableMessage) {
          const message = document.createElement("p");
          message.className = "subject-missing";
          message.textContent = unavailableMessage;
          list.append(message);
        }

        results.replaceChildren(heading, list);
        results.hidden = false;
      }

      function parseWorkbook(buffer, subjectName, studentId) {
        if (!window.XLSX) {
          throw new Error("Không tải được thư viện đọc Excel. Hãy kiểm tra kết nối mạng rồi tải lại trang.");
        }
        const workbook = XLSX.read(buffer, { type: "array", cellDates: false });
        const firstSheetName = workbook.SheetNames[0];
        if (!firstSheetName) {
          throw new Error(`File môn ${subjectName} không có sheet.`);
        }
        const rows = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheetName], {
          header: 1,
          raw: false,
          defval: ""
        });
        const target = studentId.trim();
        const match = rows.find((row) => escapeText(row[1]) === target);
        if (!match) {
          return { subjectName, notFound: true };
        }

        const headerRow = rows.find((row) =>
          [2, 3, 4, 5].some((column) => escapeText(row[column]))
        );
        const labels = [2, 3, 4, 5].map((column, index) =>
          escapeText(headerRow && headerRow[column]) || `Cột ${column + 1}`
        );
        return {
          subjectName,
          labels,
          values: [2, 3, 4, 5].map((column) => escapeText(match[column]))
        };
      }

      async function readDirectoryListing(grade) {
        const response = await fetch(`./${grade}/`, { cache: "no-store" });
        if (!response.ok) {
          throw new Error(`Không đọc được danh sách file khối ${grade} (HTTP ${response.status}).`);
        }
        const html = await response.text();
        const documentFromListing = new DOMParser().parseFromString(html, "text/html");
        const baseUrl = new URL(`./${grade}/`, window.location.href);
        const files = [];
        for (const link of documentFromListing.querySelectorAll("a[href]")) {
          const url = new URL(link.getAttribute("href"), baseUrl);
          if (url.origin !== baseUrl.origin || !url.pathname.startsWith(baseUrl.pathname)) continue;
          const filename = decodeURIComponent(url.pathname.slice(baseUrl.pathname.length));
          if (!filename || filename.includes("/") || !/\.(xlsx|xls)$/i.test(filename) || filename.startsWith("~$")) continue;
          files.push({ filename, source: url.href });
        }
        return files;
      }

      async function refreshDirectoryListings() {
        let allLoaded = true;
        const foundByGrade = new Map();
        for (const grade of ["10", "11", "12"]) {
          try {
            foundByGrade.set(grade, await readDirectoryListing(grade));
          } catch {
            allLoaded = false;
          }
        }
        if (!allLoaded) return false;
        for (const [grade, files] of foundByGrade) {
          gradeFiles.set(grade, new Map());
          subjectCatalog.set(grade, new Map());
          files.forEach(({ filename, source }) => addFile(grade, filename, source));
        }
        hasDirectoryListing = true;
        return true;
      }

      function listSubjectsForGrade(grade) {
        const subjects = new Map();
        for (const [catalogGrade, catalog] of subjectCatalog) {
          for (const [key, subjectName] of catalog) {
            if (catalogGrade === grade || !subjects.has(key)) subjects.set(key, subjectName);
          }
        }
        return [...subjects.values()].sort((a, b) => a.localeCompare(b, "vi"));
      }

      async function getFileBuffer(source) {
        const response = await fetch(source);
        if (!response.ok) throw new Error(`Không tải được file ${source.split("/").pop()} (HTTP ${response.status}).`);
        return response.arrayBuffer();
      }

      async function search() {
        if (isSearching) return;
        const studentId = studentIdInput.value.trim();
        clearResults();
        if (!selectedGrade) {
          showStatus("Vui lòng chọn khối lớp trước khi tra cứu.", true);
          return;
        }
        if (!studentId) {
          showStatus("Vui lòng nhập số báo danh.", true);
          studentIdInput.focus();
          return;
        }
        const selectedFiles = filesForGrade(selectedGrade);
        if (!selectedFiles.length && !hasDirectoryListing) {
          showStatus("Dữ liệu điểm hiện chưa sẵn sàng. Vui lòng thử lại sau.", true);
          return;
        }

        isSearching = true;
        searchButton.disabled = true;
        showStatus("Đang tra cứu điểm…");
        const records = [];
        const failures = [];
        const subjects = listSubjectsForGrade(selectedGrade);
        const availableByKey = gradeFiles.get(selectedGrade) || new Map();

        for (const subjectName of subjects) {
          const file = availableByKey.get(subjectKey(subjectName));
          if (!file) {
            records.push({ subjectName, missing: true });
            continue;
          }
          try {
            const buffer = await getFileBuffer(file.source);
            records.push(parseWorkbook(buffer, subjectName, studentId));
          } catch (error) {
            failures.push(`${subjectName}: ${error.message}`);
          }
        }

        if (!subjects.length) {
          showStatus(`Chưa có file điểm môn học trong thư mục khối ${selectedGrade}.`, true);
          isSearching = false;
          searchButton.disabled = false;
          return;
        }

        const notFoundCount = records.filter((record) => record.notFound).length;
        const availableCount = records.filter((record) => !record.missing).length;
        const unavailableMessage = failures.length
          ? `Không đọc được ${failures.length} file: ${failures.join(" · ")}`
          : "";
        showResults(studentId, records, unavailableMessage);
        const summary = failures.length
          ? "Một số file gặp lỗi khi đọc; xem thông báo bên dưới kết quả."
          : availableCount > 0 && notFoundCount === availableCount
            ? "Không tìm thấy số báo danh trong các file môn học đã có."
            : "Đã tra cứu xong.";
        showStatus(summary);
        isSearching = false;
        searchButton.disabled = false;
      }

      grades.forEach((button) => {
        button.addEventListener("click", () => {
          selectedGrade = button.dataset.grade;
          grades.forEach((gradeButton) => {
            gradeButton.setAttribute("aria-pressed", String(gradeButton === button));
          });
          clearResults();
          showStatus("");
        });
      });

      form.addEventListener("submit", (event) => {
        event.preventDefault();
        search();
      });

      refreshDirectoryListings();
    })();
