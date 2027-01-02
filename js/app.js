(() => {
  // ---------- Helpers ----------
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => document.querySelectorAll(sel);
  const todayKey = () => new Date().toISOString().slice(0, 10);

  let toastTimer = null;
  function showToast(msg) {
    const toast = $("#toast");
    toast.textContent = msg;
    toast.classList.add("show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toast.classList.remove("show"), 2600);
  }

  // Gentle Web Audio chime (no external audio files needed)
  function playChime() {
    if (!$("#chimeToggle")?.checked) return;
    try {
      const ctx = new (window.AudioContext || window.webkitAudioContext)();
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = "sine";
      osc.frequency.setValueAtTime(528, ctx.currentTime);
      gain.gain.setValueAtTime(0.001, ctx.currentTime);
      gain.gain.exponentialRampToValueAtTime(0.18, ctx.currentTime + 0.08);
      gain.gain.exponentialRampToValueAtTime(0.0001, ctx.currentTime + 2.4);
      osc.connect(gain);
      gain.connect(ctx.destination);
      osc.start();
      osc.stop(ctx.currentTime + 2.5);
    } catch (_) {}
  }

  // ---------- Tab Navigation ----------
  function switchTab(targetId) {
    $$(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === targetId));
    $$(".nav-btn").forEach((b) => b.classList.toggle("active", b.dataset.target === targetId));
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  $$(".nav-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.target));
  });

  $$("[data-goto]").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.goto));
  });

  // ---------- Daily Quotes ----------
  const quotes = [
    "When the heart is calm and clear, every step in life becomes effortless and purposeful.",
    "Simplicity is the natural language of a peaceful heart.",
    "Give a few quiet minutes to your inner self each morning, and the whole day aligns gently.",
    "True clarity arrives not by forcing the mind, but by resting softly in the heart.",
    "Gratitude turns an ordinary evening into a moment of deep inner fullness."
  ];
  let quoteIdx = 0;
  $("#nextQuoteBtn").addEventListener("click", () => {
    quoteIdx = (quoteIdx + 1) % quotes.length;
    $("#dailyQuote").textContent = `"${quotes[quoteIdx]}"`;
  });

  // ---------- Daily Practice Tracker & Stats ----------
  const STORAGE_PRACTICE = "hfn_practice_v1";
  const STORAGE_STATS = "hfn_stats_v1";

  function loadPractice() {
    const all = JSON.parse(localStorage.getItem(STORAGE_PRACTICE) || "{}");
    return all[todayKey()] || { morning: false, cleaning: false, prayer: false };
  }

  function savePractice(state) {
    const all = JSON.parse(localStorage.getItem(STORAGE_PRACTICE) || "{}");
    all[todayKey()] = state;
    localStorage.setItem(STORAGE_PRACTICE, JSON.stringify(all));
    renderPractice();
  }

  function computeStreak() {
    const all = JSON.parse(localStorage.getItem(STORAGE_PRACTICE) || "{}");
    let streak = 0;
    const d = new Date();
    for (let i = 0; i < 365; i++) {
      const key = d.toISOString().slice(0, 10);
      const day = all[key];
      if (day && (day.morning || day.cleaning || day.prayer)) {
        streak++;
        d.setDate(d.getDate() - 1);
      } else {
        break;
      }
    }
    return streak;
  }

  function renderPractice() {
    const state = loadPractice();
    let done = 0;
    $$("#practiceChecklist input[type='checkbox']").forEach((cb) => {
      const key = cb.dataset.practice;
      cb.checked = !!state[key];
      if (cb.checked) done++;
    });
    $("#practiceProgress").textContent = `${done} / 3 Done`;
    $("#streakCount").textContent = computeStreak();
  }

  $$("#practiceChecklist input[type='checkbox']").forEach((cb) => {
    cb.addEventListener("change", () => {
      const state = loadPractice();
      state[cb.dataset.practice] = cb.checked;
      savePractice(state);
      if (cb.checked) showToast("Practice updated!");
    });
  });

  function renderStats() {
    const stats = JSON.parse(localStorage.getItem(STORAGE_STATS) || '{"sessions":0,"minutes":0}');
    $("#totalSessions").textContent = stats.sessions;
    $("#totalMinutes").textContent = stats.minutes;
  }

  function logSession(minutes) {
    const stats = JSON.parse(localStorage.getItem(STORAGE_STATS) || '{"sessions":0,"minutes":0}');
    stats.sessions += 1;
    stats.minutes += minutes;
    localStorage.setItem(STORAGE_STATS, JSON.stringify(stats));
    renderStats();
  }

  // ---------- Meditation Timer ----------
  let selectedMinutes = 15;
  let remainingSeconds = selectedMinutes * 60;
  let timerInterval = null;
  let isRunning = false;

  function formatTime(sec) {
    const m = Math.floor(sec / 60);
    const s = sec % 60;
    return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
  }

  function updateTimerUI() {
    $("#timerDisplay").textContent = formatTime(remainingSeconds);
  }

  function stopTimer() {
    clearInterval(timerInterval);
    timerInterval = null;
    isRunning = false;
    $("#startPauseBtn").textContent = "Start Sitting";
    $("#breathHalo").classList.remove("breathing");
  }

  $$("#timerPresets .chip").forEach((chip) => {
    chip.addEventListener("click", () => {
      stopTimer();
      $$("#timerPresets .chip").forEach((c) => c.classList.remove("active"));
      chip.classList.add("active");
      selectedMinutes = parseInt(chip.dataset.min, 10);
      remainingSeconds = selectedMinutes * 60;
      $("#timerStatus").textContent = "Ready when you are";
      updateTimerUI();
    });
  });

  $("#startPauseBtn").addEventListener("click", () => {
    if (isRunning) {
      stopTimer();
      $("#timerStatus").textContent = "Paused";
      return;
    }
    if (remainingSeconds <= 0) {
      remainingSeconds = selectedMinutes * 60;
    }
    if (remainingSeconds === selectedMinutes * 60) {
      playChime();
    }
    isRunning = true;
    $("#startPauseBtn").textContent = "Pause";
    $("#timerStatus").textContent = "Resting in stillness...";
    $("#breathHalo").classList.add("breathing");

    timerInterval = setInterval(() => {
      remainingSeconds--;
      updateTimerUI();
      if (remainingSeconds <= 0) {
        stopTimer();
        playChime();
        logSession(selectedMinutes);
        $("#timerStatus").textContent = "Sitting complete. That's all.";
        showToast(`${selectedMinutes} min sitting logged!`);
      }
    }, 1000);
  });

  $("#resetTimerBtn").addEventListener("click", () => {
    stopTimer();
    remainingSeconds = selectedMinutes * 60;
    $("#timerStatus").textContent = "Ready when you are";
    updateTimerUI();
  });

  // ---------- Spiritual Diary ----------
  const STORAGE_DIARY = "hfn_diary_v1";
  let selectedMood = "Peaceful";

  $$("#moodSelector .chip").forEach((chip) => {
    chip.addEventListener("click", () => {
      $$("#moodSelector .chip").forEach((c) => c.classList.remove("active"));
      chip.classList.add("active");
      selectedMood = chip.dataset.mood;
    });
  });

  function renderDiary() {
    const entries = JSON.parse(localStorage.getItem(STORAGE_DIARY) || "[]");
    $("#diaryCount").textContent = `${entries.length} ${entries.length === 1 ? "entry" : "entries"}`;
    const list = $("#diaryList");
    if (!entries.length) {
      list.innerHTML = `<p class="empty-state">Abhi koi entry nahi hai. Upar apna pehla note likhein.</p>`;
      return;
    }
    list.innerHTML = "";
    entries.forEach((entry) => {
      const div = document.createElement("div");
      div.className = "entry-item";
      div.innerHTML = `
        <div class="entry-meta">
          <span class="entry-tag">${entry.mood}</span>
          <span>${entry.date}</span>
          <button type="button" class="delete-entry-btn" data-id="${entry.id}">Delete</button>
        </div>
        <p class="entry-text"></p>
      `;
      div.querySelector(".entry-text").textContent = entry.text;
      div.querySelector(".delete-entry-btn").addEventListener("click", () => {
        const updated = entries.filter((e) => e.id !== entry.id);
        localStorage.setItem(STORAGE_DIARY, JSON.stringify(updated));
        renderDiary();
        showToast("Entry deleted");
      });
      list.appendChild(div);
    });
  }

  $("#saveDiaryBtn").addEventListener("click", () => {
    const text = $("#diaryInput").value.trim();
    if (!text) {
      showToast("Kripya pehle kuch likhein");
      return;
    }
    const entries = JSON.parse(localStorage.getItem(STORAGE_DIARY) || "[]");
    entries.unshift({
      id: Date.now(),
      mood: selectedMood,
      date: new Date().toLocaleDateString("en-IN", { day: "numeric", month: "short", year: "numeric" }),
      text
    });
    localStorage.setItem(STORAGE_DIARY, JSON.stringify(entries));
    $("#diaryInput").value = "";
    renderDiary();
    showToast("Diary entry saved!");
  });

  // ---------- Connect / Registration Form ----------
  const STORAGE_SUBMISSIONS = "hfn_submissions_v1";

  function renderSubmissions() {
    const items = JSON.parse(localStorage.getItem(STORAGE_SUBMISSIONS) || "[]");
    const card = $("#submissionsCard");
    const list = $("#submissionsList");
    if (!items.length) {
      card.style.display = "none";
      return;
    }
    card.style.display = "block";
    list.innerHTML = "";
    items.forEach((item) => {
      const div = document.createElement("div");
      div.className = "entry-item";
      div.innerHTML = `
        <div class="entry-meta">
          <span class="entry-tag"></span>
          <span></span>
        </div>
        <p class="entry-text"></p>
      `;
      div.querySelector(".entry-tag").textContent = item.sessionType;
      div.querySelector(".entry-meta span:last-child").textContent = item.date;
      div.querySelector(".entry-text").textContent =
        `${item.name} • ${item.phone} • ${item.city}` + (item.message ? `
"${item.message}"` : "");
      list.appendChild(div);
    });
  }

  $("#connectForm").addEventListener("submit", (e) => {
    e.preventDefault();
    const name = $("#userName").value.trim();
    const phone = $("#userPhone").value.trim();
    const email = $("#userEmail").value.trim();
    const city = $("#userCity").value.trim();
    const sessionType = $("#sessionType").value;
    const message = $("#userMessage").value.trim();

    if (!name || !phone || !city) {
      showToast("Kripya Name, Mobile Number aur City bharein");
      return;
    }

    const items = JSON.parse(localStorage.getItem(STORAGE_SUBMISSIONS) || "[]");
    items.unshift({
      id: Date.now(),
      name,
      phone,
      email,
      city,
      sessionType,
      message,
      date: new Date().toLocaleDateString("en-IN", { day: "numeric", month: "short", year: "numeric" })
    });
    localStorage.setItem(STORAGE_SUBMISSIONS, JSON.stringify(items));
    $("#connectForm").reset();
    renderSubmissions();
    showToast("Submitted successfully!");
  });

  $("#clearSubmissionsBtn").addEventListener("click", () => {
    localStorage.removeItem(STORAGE_SUBMISSIONS);
    renderSubmissions();
    showToast("Saved submissions cleared");
  });

  // ---------- Register Service Worker (for PWA hosting) ----------
  if ("serviceWorker" in navigator && location.protocol.startsWith("http")) {
    navigator.serviceWorker.register("sw.js").catch(() => {});
  }

  // ---------- Initial Render ----------
  renderPractice();
  renderStats();
  updateTimerUI();
  renderDiary();
  renderSubmissions();
})();
