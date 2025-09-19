// ذخیره داده‌ها
let correctAnswers = {};
let studentAnswers = [];
let results = [];
let branches = new Set();

// عناصر DOM
const correctAnswersInput = document.getElementById('correct-answers');
const studentAnswersInput = document.getElementById('student-answers');
const processBtn = document.getElementById('process-btn');
const resultsSection = document.getElementById('results-section');
const correctAnswersSection = document.getElementById('correct-answers-section');
const studentAnswersSection = document.getElementById('student-answers-section');
const correctAnswersProgress = document.getElementById('correct-answers-progress');
const studentAnswersProgress = document.getElementById('student-answers-progress');
const studentCountBadge = document.getElementById('student-count-badge');
const questionCountBadge = document.getElementById('question-count-badge');
const branchCountBadge = document.getElementById('branch-count-badge');

// رویدادهای انتخاب فایل
correctAnswersInput.addEventListener('change', function (e) {
    handleFileUpload(e,
        correctAnswersProgress,
        document.getElementById('correct-answers-status'),
        processCorrectAnswersFile,
        correctAnswersSection
    );
});

studentAnswersInput.addEventListener('change', function (e) {
    handleFileUpload(e,
        studentAnswersProgress,
        document.getElementById('student-answers-status'),
        processStudentAnswersFile,
        studentAnswersSection
    );
});

// تابع عمومی برای پردازش آپلود فایل
function handleFileUpload(event, progressElement, statusElement, processFunction, sectionElement) {
    const file = event.target.files[0];
    if (!file) return;

    // نمایش نوار پیشرفت
    progressElement.style.display = 'block';
    const progressBar = progressElement.querySelector('.progress-bar');
    progressBar.style.width = '30%';

    // تغییر ظاهر بخش آپلود
    sectionElement.classList.add('active');

    const reader = new FileReader();
    reader.onload = function (e) {
        try {
            progressBar.style.width = '70%';

            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });

            // پردازش فایل
            processFunction(workbook, statusElement);

            progressBar.style.width = '100%';
            setTimeout(() => {
                progressElement.style.display = 'none';
                progressBar.style.width = '0%';
            }, 500);

            // بررسی آیا هر دو فایل آپلود شده‌اند
            if (Object.keys(correctAnswers).length > 0 && studentAnswers.length > 0) {
                processBtn.disabled = false;
            }
        } catch (error) {
            progressBar.style.width = '0%';
            progressElement.style.display = 'none';
            sectionElement.classList.remove('active');
            showError(statusElement, `خطا در پردازش فایل: ${error.message}`);
        }
    };

    reader.onerror = function () {
        progressBar.style.width = '0%';
        progressElement.style.display = 'none';
        sectionElement.classList.remove('active');
        showError(statusElement, 'خطا در خواندن فایل');
    };

    reader.readAsArrayBuffer(file);
}

// پردازش فایل پاسخ‌های صحیح
function processCorrectAnswersFile(workbook, statusElement) {
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: ['question', 'answer'] });

    correctAnswers = {};
    jsonData.forEach(row => {
        if (row.question && row.answer) {
            const answer = row.answer.toString().trim();
            if (['1', '2', '3', '4'].includes(answer)) {
                correctAnswers[row.question] = answer;
            }
        }
    });

    if (Object.keys(correctAnswers).length === 0) {
        throw new Error('پاسخ صحیحی یافت نشد');
    }

    showSuccess(statusElement,
        `<i class="fas fa-check-circle"></i> فایل با موفقیت بارگذاری شد. 
         <strong>${Object.keys(correctAnswers).length} سوال</strong> پردازش شد.`);

    questionCountBadge.textContent = `${Object.keys(correctAnswers).length} سوال`;
}

// پردازش فایل پاسخ‌های دانش‌آموزان
function processStudentAnswersFile(workbook, statusElement) {
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });

    if (jsonData.length < 2) {
        throw new Error('فایل باید حداقل یک دانش‌آموز داشته باشد');
    }

    // استخراج نام سوالات از ردیف اول (شروع از ستون سوم)
    const questions = jsonData[0].slice(2);

    // پردازش پاسخ هر دانش‌آموز
    studentAnswers = [];
    branches = new Set();

    for (let i = 1; i < jsonData.length; i++) {
        const row = jsonData[i];
        if (row.length === 0) continue;

        const studentName = row[0];
        const branch = row[1] ? row[1].toString().trim().toUpperCase() : 'N/A';

        branches.add(branch);
        const answers = {};

        for (let j = 2; j < row.length; j++) {
            if (j - 2 < questions.length) {
                const answer = row[j] ? row[j].toString().trim() : '';
                if (answer === '' || ['1', '2', '3', '4'].includes(answer)) {
                    answers[questions[j - 2]] = answer;
                }
            }
        }

        studentAnswers.push({
            name: studentName,
            branch: branch,
            answers: answers
        });
    }

    if (studentAnswers.length === 0) {
        throw new Error('پاسخ دانش‌آموزی یافت نشد');
    }

    showSuccess(statusElement,
        `<i class="fas fa-check-circle"></i> فایل با موفقیت بارگذاری شد. 
         <strong>${studentAnswers.length} دانش‌آموز</strong> از 
         <strong>${branches.size} شعبه</strong> پردازش شد.`);

    studentCountBadge.textContent = `${studentAnswers.length} دانش‌آموز`;
    branchCountBadge.textContent = `${branches.size} شعبه`;
}

// نمایش پیام موفقیت
function showSuccess(element, message) {
    element.innerHTML = `<div class="status success"><i class="fas fa-check-circle"></i> ${message}</div>`;
}

// نمایش پیام خطا
function showError(element, message) {
    element.innerHTML = `<div class="status error"><i class="fas fa-exclamation-circle"></i> ${message}</div>`;
}

// پردازش نتایج
processBtn.addEventListener('click', function () {
    if (Object.keys(correctAnswers).length === 0) {
        showError(document.getElementById('correct-answers-status'), 'لطفاً فایل پاسخ‌های صحیح را بارگذاری کنید');
        return;
    }

    if (studentAnswers.length === 0) {
        showError(document.getElementById('student-answers-status'), 'لطفاً فایل پاسخ‌های دانش‌آموزان را بارگذاری کنید');
        return;
    }

    // نمایش انیمیشن پردازش
    processBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> در حال محاسبه...';
    processBtn.disabled = true;

    // استفاده از setTimeout برای اجازه دادن به UI برای آپدیت شدن
    setTimeout(() => {
        calculateResults();
        displayResults();
        resultsSection.style.display = 'block';

        processBtn.innerHTML = '<i class="fas fa-calculator"></i> محاسبه نتایج';
        processBtn.disabled = false;

        // اسکرول به بخش نتایج
        resultsSection.scrollIntoView({ behavior: 'smooth' });
    }, 100);
});

// محاسبه نتایج
function calculateResults() {
    results = studentAnswers.map(student => {
        let correctCount = 0;
        let wrongCount = 0;
        let emptyCount = 0;
        const details = {};

        Object.keys(correctAnswers).forEach(question => {
            const studentAnswer = student.answers[question] || '';
            const correctAnswer = correctAnswers[question];

            if (studentAnswer === '') {
                emptyCount++;
                details[question] = 'پاسخ نداده';
            } else if (studentAnswer === correctAnswer) {
                correctCount++;
                details[question] = 'صحیح';
            } else {
                wrongCount++;
                details[question] = 'غلط';
            }
        });

        const totalQuestions = Object.keys(correctAnswers).length;
        const score = (correctCount / totalQuestions) * 100;

        return {
            name: student.name,
            branch: student.branch,
            correct: correctCount,
            wrong: wrongCount,
            empty: emptyCount,
            score: score.toFixed(2),
            details: details
        };
    });
}

// نمایش نتایج در جدول
function displayResults() {
    const table = document.createElement('table');

    // سرستون‌ها
    const thead = document.createElement('thead');
    const headerRow = document.createElement('tr');

    ['نام دانش‌آموز', 'شعبه', 'پاسخ صحیح', 'پاسخ غلط', 'پاسخ نداده', 'نمره (درصد)'].forEach(text => {
        const th = document.createElement('th');
        th.textContent = text;
        headerRow.appendChild(th);
    });

    thead.appendChild(headerRow);
    table.appendChild(thead);

    // داده‌ها
    const tbody = document.createElement('tbody');

    // مرتب‌سازی نتایج بر اساس نمره (نزولی)
    results.sort((a, b) => b.score - a.score);

    results.forEach(result => {
        const row = document.createElement('tr');

        // نام دانش‌آموز
        const nameCell = document.createElement('td');
        nameCell.textContent = result.name;
        row.appendChild(nameCell);

        // شعبه دانش‌آموز
        const branchCell = document.createElement('td');
        branchCell.textContent = result.branch;
        branchCell.style.fontWeight = 'bold';
        row.appendChild(branchCell);

        // پاسخ صحیح
        const correctCell = document.createElement('td');
        correctCell.textContent = result.correct;
        correctCell.style.color = '#28a745';
        correctCell.style.fontWeight = 'bold';
        row.appendChild(correctCell);

        // پاسخ غلط
        const wrongCell = document.createElement('td');
        wrongCell.textContent = result.wrong;
        wrongCell.style.color = '#dc3545';
        row.appendChild(wrongCell);

        // پاسخ نداده
        const emptyCell = document.createElement('td');
        emptyCell.textContent = result.empty;
        emptyCell.style.color = '#6c757d';
        row.appendChild(emptyCell);

        // نمره
        const scoreCell = document.createElement('td');
        scoreCell.textContent = result.score + '%';

        // رنگ‌بندی نمره
        const score = parseFloat(result.score);
        if (score >= 80) {
            scoreCell.style.color = '#28a745';
        } else if (score >= 50) {
            scoreCell.style.color = '#fd7e14';
        } else {
            scoreCell.style.color = '#dc3545';
        }

        scoreCell.style.fontWeight = 'bold';
        row.appendChild(scoreCell);

        tbody.appendChild(row);
    });

    table.appendChild(tbody);

    document.getElementById('results-table').innerHTML = '';
    document.getElementById('results-table').appendChild(table);
}

// دانلود نتایج
document.getElementById('download-btn').addEventListener('click', function () {
    if (results.length === 0) {
        showError(document.getElementById('results-table'), 'هیچ نتیجه‌ای برای دانلود وجود ندارد');
        return;
    }

    try {
        // نمایش وضعیت دانلود
        const downloadBtn = document.getElementById('download-btn');
        const originalHtml = downloadBtn.innerHTML;
        downloadBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> در حال آماده‌سازی فایل...';
        downloadBtn.disabled = true;

        setTimeout(() => {
            try {
                const wb = XLSX.utils.book_new();

                // شیت نتایج کلی
                const summaryData = [
                    ['نام دانش‌آموز', 'شعبه', 'پاسخ صحیح', 'پاسخ غلط', 'پاسخ نداده', 'نمره (درصد)'],
                    ...results.map(r => [r.name, r.branch, r.correct, r.wrong, r.empty, r.score])
                ];
                const summarySheet = XLSX.utils.aoa_to_sheet(summaryData);
                XLSX.utils.book_append_sheet(wb, summarySheet, "نتایج کلی");

                // شیت جزئیات پاسخ‌ها
                const questions = Object.keys(correctAnswers);
                const detailsData = [
                    ['نام دانش‌آموز', 'شعبه', ...questions],
                    ...results.map(r => [r.name, r.branch, ...questions.map(q => r.details[q])])
                ];
                const detailsSheet = XLSX.utils.aoa_to_sheet(detailsData);
                XLSX.utils.book_append_sheet(wb, detailsSheet, "جزئیات پاسخ‌ها");

                // شیت پاسخ‌های صحیح
                const correctAnswersData = [
                    ['شماره سوال', 'پاسخ صحیح'],
                    ...Object.entries(correctAnswers).map(([q, a]) => [q, a])
                ];
                const correctSheet = XLSX.utils.aoa_to_sheet(correctAnswersData);
                XLSX.utils.book_append_sheet(wb, correctSheet, "پاسخ‌های صحیح");

                // گروه‌بندی بر اساس شعبه و ساخت شیت برای هر شعبه
                const branchGroups = {};
                results.forEach(student => {
                    if (!branchGroups[student.branch]) {
                        branchGroups[student.branch] = [];
                    }
                    branchGroups[student.branch].push(student);
                });

                Object.entries(branchGroups).forEach(([branchName, students]) => {
                    // مرتب‌سازی نزولی بر اساس نمره
                    students.sort((a, b) => parseFloat(b.score) - parseFloat(a.score));

                    const sheetData = [
                        ['نام دانش‌آموز', 'پاسخ صحیح', 'پاسخ غلط', 'پاسخ نداده', 'نمره (درصد)'],
                        ...students.map(s => [s.name, s.correct, s.wrong, s.empty, s.score])
                    ];

                    const sheet = XLSX.utils.aoa_to_sheet(sheetData);

                    // نام شیت نهایتاً باید کمتر از 31 کاراکتر باشد
                    let sheetName = `شعبه ${branchName}`;
                    if (sheetName.length > 31) sheetName = sheetName.slice(0, 28) + '...';

                    XLSX.utils.book_append_sheet(wb, sheet, sheetName);
                });

                // دانلود فایل
                const date = new Date().toLocaleDateString('fa-IR').replace(/\//g, '-');
                XLSX.writeFile(wb, `نتایج_آزمون_${date}.xlsx`);

            } catch (error) {
                showError(document.getElementById('results-table'), 'خطا در تولید فایل اکسل: ' + error.message);
            } finally {
                downloadBtn.innerHTML = originalHtml;
                downloadBtn.disabled = false;
            }
        }, 500);

    } catch (error) {
        showError(document.getElementById('results-table'), 'خطا در تولید فایل اکسل: ' + error.message);
    }
});