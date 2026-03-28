/**
 * MCQ Practice App Pro - Logic Rebuilt
 */

document.addEventListener('DOMContentLoaded', () => {
    // --- State & Config ---
    const state = {
        activeSubject: null,
        allQuestions: [],
        currentSet: [],
        currentIdx: 0,
        score: 0,
        answered: false,
        results: { correct: 0, wrong: 0, total: 0, history: [] },
        timer: { timeLeft: 30, interval: null },
        settings: { shuffle: true, timer: false }
    };

    // --- Saved Data (localStorage) ---
    const savedData = {
        man: JSON.parse(localStorage.getItem('mcq_data_man') || '[]'),
        eti: JSON.parse(localStorage.getItem('mcq_data_eti') || '[]'),
        stats: JSON.parse(localStorage.getItem('mcq_app_stats') || '{}') // {man: score, eti: score}
    };

    // --- DOM Elements ---
    const screens = {
        home: document.getElementById('screen-home'),
        upload: document.getElementById('screen-upload'),
        quiz: document.getElementById('screen-quiz'),
        result: document.getElementById('screen-result')
    };

    const nav = {
        activeBadge: document.getElementById('active-subject-badge'),
        subjectName: document.getElementById('subject-name-display'),
        themeToggle: document.getElementById('theme-toggle'),
        goHomeBtns: document.querySelectorAll('.go-home'),
        restartQuiz: document.getElementById('restart-quiz-btn'),
        exitQuiz: document.getElementById('exit-quiz')
    };

    const upload = {
        title: document.getElementById('upload-title'),
        desc: document.getElementById('upload-desc'),
        dropZone: document.getElementById('drop-zone'),
        fileInput: document.getElementById('file-input'),
        hint: document.getElementById('hint-text')
    };

    const quiz = {
        count: document.getElementById('item-count'),
        score: document.getElementById('score-display'),
        timer: document.getElementById('timer-display'),
        progressBar: document.getElementById('progress-bar-fill'),
        qIdxBadge: document.getElementById('q-index'),
        questionText: document.getElementById('question-text'),
        optionsList: document.getElementById('options-list'),
        prevBtn: document.getElementById('prev-btn'),
        nextBtn: document.getElementById('next-btn')
    };

    const results = {
        subject: document.getElementById('res-subject'),
        percent: document.getElementById('res-percent'),
        path: document.getElementById('score-path'),
        correct: document.getElementById('res-correct'),
        wrong: document.getElementById('res-wrong'),
        total: document.getElementById('res-total'),
        retryBtn: document.getElementById('retry-btn'),
        reviewBtn: document.getElementById('review-btn'),
        reviewSection: document.getElementById('review-section'),
        reviewList: document.getElementById('review-list')
    };

    // --- Initialization ---
    updateGlobalUI();

    function updateGlobalUI() {
        const manStats = document.getElementById('man-stats');
        const etiStats = document.getElementById('eti-stats');

        if (savedData.man.length > 0) {
            manStats.innerHTML = `<span class="badge q-count">✓ ${savedData.man.length} Loaded</span>`;
            if (savedData.stats.man) manStats.innerHTML += ` <span class="badge last-score">Last: ${savedData.stats.man}%</span>`;
        } else {
            manStats.innerHTML = `<span class="badge">No Questions Loaded</span>`;
        }

        if (savedData.eti.length > 0) {
            etiStats.innerHTML = `<span class="badge q-count">✓ ${savedData.eti.length} Loaded</span>`;
            if (savedData.stats.eti) etiStats.innerHTML += ` <span class="badge last-score">Last: ${savedData.stats.eti}%</span>`;
        } else {
            etiStats.innerHTML = `<span class="badge">No Questions Loaded</span>`;
        }
    }

    // --- Screen Handlers ---
    function showScreen(screenKey) {
        Object.values(screens).forEach(s => s.classList.remove('active'));
        screens[screenKey].classList.add('active');
        window.scrollTo(0, 0);
    }

    // --- Navigation Listeners ---
    nav.goHomeBtns.forEach(btn => btn.addEventListener('click', () => {
        showScreen('home');
        nav.activeBadge.style.display = 'none';
        updateGlobalUI();
        stopTimer();
    }));

    document.querySelectorAll('.select-subject').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const subject = e.target.dataset.subject;
            state.activeSubject = subject;
            state.settings.shuffle = document.getElementById(`shuffle-${subject}`).checked;
            state.settings.timer = document.getElementById(`timer-${subject}`).checked;

            if (savedData[subject].length > 0) {
                state.allQuestions = savedData[subject];
                initQuizFlow();
            } else {
                upload.title.textContent = `Upload ${subject.toUpperCase()} File`;
                upload.desc.textContent = subject === 'man' ? 'Select MAN QUESTION BANK updated' : 'Select ETI MCQS CT2';
                showScreen('upload');
            }
        });
    });

    nav.exitQuiz.addEventListener('click', () => {
        if (confirm("End session? Progress will be lost.")) {
            showScreen('home');
            nav.activeBadge.style.display = 'none';
            stopTimer();
        }
    });

    nav.restartQuiz.addEventListener('click', () => {
        if (confirm("Restart this session?")) initQuizFlow();
    });

    // --- Upload Logic ---
    upload.dropZone.addEventListener('click', () => upload.fileInput.click());
    upload.fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) handleExcelFile(e.target.files[0]);
    });

    function handleExcelFile(file) {
        const reader = new FileReader();
        reader.onload = (e) => {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const json = XLSX.utils.sheet_to_json(sheet);

            if (json.length === 0) {
                alert("File is empty!");
                return;
            }

            const parsed = json.map(row => {
                const keys = Object.keys(row);
                return {
                    question: row['Question'] || row['question'] || row[keys[0]],
                    options: [
                        row['Option A'] || row['A'] || row[keys[1]],
                        row['Option B'] || row['B'] || row[keys[2]],
                        row['Option C'] || row['C'] || row[keys[3]],
                        row['Option D'] || row['D'] || row[keys[4]]
                    ].filter(o => o !== undefined),
                    answer: row['Correct Answer'] || row['Answer'] || row['answer'] || row[keys[5]]
                }
            }).filter(q => q.question && q.options.length >= 2);

            if (parsed.length === 0) {
                alert("Could not find valid questions. Required format: Question, Option A/B/C/D, Correct Answer.");
                return;
            }

            savedData[state.activeSubject] = parsed;
            localStorage.setItem(`mcq_data_${state.activeSubject}`, JSON.stringify(parsed));
            state.allQuestions = parsed;
            initQuizFlow();
        };
        reader.readAsArrayBuffer(file);
    }

    // --- Quiz Engine ---
    function initQuizFlow() {
        nav.subjectName.textContent = state.activeSubject.toUpperCase();
        nav.activeBadge.style.display = 'block';

        let list = [...state.allQuestions];
        if (state.settings.shuffle) {
            for (let i = list.length - 1; i > 0; i--) {
                const j = Math.floor(Math.random() * (i + 1));
                [list[i], list[j]] = [list[j], list[i]];
            }
        }

        state.currentSet = list;
        state.currentIdx = 0;
        state.score = 0;
        state.results = { correct: 0, wrong: 0, total: list.length, history: [] };
        
        showScreen('quiz');
        renderQuestion();
    }

    function renderQuestion() {
        const q = state.currentSet[state.currentIdx];
        const letters = ['A', 'B', 'C', 'D'];
        
        // Check if already answered in history
        const hist = state.results.history.find(h => h.question === q.question);
        state.answered = !!hist;
        
        quiz.nextBtn.disabled = !state.answered;
        quiz.prevBtn.disabled = state.currentIdx === 0;
        quiz.nextBtn.textContent = (state.currentIdx === state.currentSet.length - 1) ? "Finish Practice" : "Next Question";

        quiz.qIdxBadge.textContent = `Q${state.currentIdx + 1}`;
        quiz.count.textContent = `Question ${state.currentIdx + 1} of ${state.currentSet.length}`;
        quiz.score.textContent = `Score: ${state.score}`;
        quiz.progressBar.style.width = `${(state.currentIdx / state.currentSet.length) * 100}%`;
        quiz.questionText.textContent = q.question;
        quiz.optionsList.innerHTML = '';

        q.options.forEach((opt, idx) => {
            const btn = document.createElement('button');
            btn.className = 'option-btn';
            btn.innerHTML = `<span class="opt-indicator">${letters[idx]}</span><span>${opt}</span>`;
            
            // Re-apply states if already answered
            if (state.answered) {
                const normalizedOpt = opt.trim().toUpperCase();
                const normalizedCorrect = String(q.answer).trim().toUpperCase();
                const normalizedSelected = String(hist.selected).trim().toUpperCase();

                // Highlight Correct One
                const isThisOptCorrect = (normalizedOpt === normalizedCorrect) || 
                                       (letters[idx] === normalizedCorrect) ||
                                       (normalizedCorrect.includes("OPTION") && normalizedCorrect.at(-1) === letters[idx]);
                
                if (isThisOptCorrect) btn.classList.add('correct');
                
                // Highlight User's Wrong Choice
                if (!hist.isCorrect && normalizedOpt === normalizedSelected) {
                    btn.classList.add('wrong');
                }
                btn.disabled = true;
            } else {
                btn.addEventListener('click', () => handleSelection(btn, opt, q.answer, idx));
            }
            quiz.optionsList.appendChild(btn);
        });

        if (state.settings.timer && !state.answered) startTimer();
        else {
            stopTimer();
            quiz.timer.style.display = 'none';
        }
    }

    function handleSelection(btn, selectedText, correctValue, selectedIdx) {
        if (state.answered) return;
        state.answered = true;
        stopTimer();

        // 1. Comparison Logic (Robust)
        const letters = ['A', 'B', 'C', 'D'];
        const normalizedCorrect = String(correctValue).trim().toUpperCase();
        const normalizedSelected = String(selectedText).trim().toUpperCase();
        
        // Is it the same text? OR is it the matching letter?
        const isCorrect = (normalizedSelected === normalizedCorrect) || 
                          (letters[selectedIdx] === normalizedCorrect) ||
                          (normalizedCorrect.endsWith(normalizedSelected)) ||
                          (normalizedCorrect.includes("OPTION") && normalizedCorrect.at(-1) === letters[selectedIdx]);

        state.results.history.push({
            question: state.currentSet[state.currentIdx].question,
            selected: selectedText,
            correct: correctValue,
            isCorrect: isCorrect
        });

        // 2. Visual Outcome
        if (isCorrect) {
            btn.classList.add('correct');
            state.score += 10;
            state.results.correct++;
            confetti({ particleCount: 30, spread: 60, origin: { y: 0.8 }, colors: ['#22c55e', '#ffffff'] });
        } else {
            if (btn) btn.classList.add('wrong');
            state.results.wrong++;
        }

        // 3. Highlight the correct answer no matter what was selected
        Array.from(quiz.optionsList.children).forEach((optionBtn, idx) => {
            const optText = optionBtn.querySelector('span:last-child').textContent.trim().toUpperCase();
            const optLetter = letters[idx];
            
            const isThisOneCorrect = (optText === normalizedCorrect) || 
                                    (optLetter === normalizedCorrect) ||
                                    (normalizedCorrect.includes("OPTION") && normalizedCorrect.at(-1) === optLetter);
            
            if (isThisOneCorrect) {
                optionBtn.classList.add('correct');
            }
            optionBtn.disabled = true; // Disable all after click
        });

        quiz.score.textContent = `Score: ${state.score}`;
        quiz.nextBtn.disabled = false;
    }

    quiz.prevBtn.addEventListener('click', () => {
        if (state.currentIdx > 0) {
            state.currentIdx--;
            renderQuestion();
        }
    });

    quiz.nextBtn.addEventListener('click', () => {
        if (state.currentIdx < state.currentSet.length - 1) {
            state.currentIdx++;
            renderQuestion();
        } else {
            finishQuiz();
        }
    });

    function finishQuiz() {
        stopTimer();
        showScreen('result');
        const pct = Math.round((state.results.correct / state.results.total) * 100);
        
        results.subject.textContent = state.activeSubject.toUpperCase();
        results.percent.textContent = `${pct}%`;
        results.path.style.strokeDasharray = `${pct}, 100`;
        results.correct.textContent = state.results.correct;
        results.wrong.textContent = state.results.wrong;
        results.total.textContent = state.results.total;
        results.reviewSection.style.display = 'none';

        // Update stats
        savedData.stats[state.activeSubject] = pct;
        localStorage.setItem('mcq_app_stats', JSON.stringify(savedData.stats));

        if (pct >= 70) {
            const end = Date.now() + 3000;
            (function frame() {
                confetti({ particleCount: 4, angle: 60, spread: 55, origin: { x: 0 } });
                confetti({ particleCount: 4, angle: 120, spread: 55, origin: { x: 1 } });
                if (Date.now() < end) requestAnimationFrame(frame);
            }());
        }
    }

    // --- Review System ---
    results.reviewBtn.addEventListener('click', () => {
        if (results.reviewSection.style.display === 'none') {
            renderReview();
            results.reviewSection.style.display = 'block';
            results.reviewSection.scrollIntoView({ behavior: 'smooth' });
        } else {
            results.reviewSection.style.display = 'none';
        }
    });

    function renderReview() {
        results.reviewList.innerHTML = '';
        state.results.history.forEach((h, i) => {
            const item = document.createElement('div');
            item.className = `review-item ${h.isCorrect ? 'pass' : 'fail'}`;
            item.innerHTML = `
                <p>Q${i+1}: ${h.question}</p>
                <span class="your-ans ${h.isCorrect ? '' : 'wrong'}">Your Choice: ${h.selected}</span>
                ${!h.isCorrect ? `<span class="correct-ans">Correct Answer: ${h.correct}</span>` : ''}
            `;
            results.reviewList.appendChild(item);
        });
    }

    results.retryBtn.addEventListener('click', initQuizFlow);

    // --- Utilities ---
    function startTimer() {
        stopTimer();
        state.timer.timeLeft = 30;
        quiz.timer.style.display = 'inline-block';
        quiz.timer.textContent = `⏱ 30s`;
        
        state.timer.interval = setInterval(() => {
            state.timer.timeLeft--;
            quiz.timer.textContent = `⏱ ${state.timer.timeLeft}s`;
            if (state.timer.timeLeft <= 0) {
                stopTimer();
                handleSelection({ classList: { add: () => {} } }, "Time Up", state.currentSet[state.currentIdx].answer);
            }
        }, 1000);
    }

    function stopTimer() {
        if (state.timer.interval) clearInterval(state.timer.interval);
    }

    nav.themeToggle.addEventListener('click', () => {
        document.body.classList.toggle('light-mode');
        const isLight = document.body.classList.contains('light-mode');
        // Simple logic for toggle icon could go here if icons were separate
    });
});
