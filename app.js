(function () {
  "use strict";

  const STORAGE_KEY = "fine_atlas_japan_dm_state_v1";
  const SCALE_KEY = "fine_atlas_japan_dm_scale_v1";
  const SENDER_KEY = "fine_atlas_japan_dm_sender_v1";
  const PAGE_SIZE = 50;

  const data = window.FINE_ATLAS_SUSHI_DM_DATA || { stores: [] };
  const stores = data.stores || [];
  const prefCounts = data.prefectureCounts || {};
  const catCounts = data.categoryCounts || {};
  const regionCounts = data.regionCounts || {};

  const ALL_47 = [
    "大阪府", "東京都", "福岡県", "兵庫県", "京都府", "愛知県", "神奈川県", "北海道", "広島県", "宮城県", "沖縄県", "石川県",
    "静岡県", "千葉県", "埼玉県", "岡山県", "岐阜県", "三重県", "茨城県", "群馬県", "香川県", "愛媛県", "熊本県", "鹿児島県",
    "滋賀県", "奈良県", "和歌山県", "長野県", "栃木県", "青森県", "岩手県", "秋田県", "山形県", "福島県",
    "新潟県", "富山県", "福井県", "山梨県",
    "鳥取県", "島根県", "山口県", "徳島県", "高知県",
    "佐賀県", "長崎県", "大分県", "宮崎県"
  ];

  let currentCat = "ALL";
  let currentRegion = "ALL";
  let currentPref = "ALL";
  let currentFish = "ALL";
  let searchQuery = "";
  let globalSender = localStorage.getItem(SENDER_KEY) || "president_full";
  let visibleLimit = PAGE_SIZE;
  let savedState = {};

  try {
    const raw = localStorage.getItem(STORAGE_KEY) || localStorage.getItem("fine_atlas_president_sushi_dm_v2");
    if (raw) savedState = JSON.parse(raw) || {};
  } catch (e) {
    savedState = {};
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(savedState));
    } catch (e) {}
    updateKPIs();
  }

  // Font scale setup (default 1.05 for 64yo executive comfort)
  const savedScale = localStorage.getItem(SCALE_KEY) || "1.05";
  document.documentElement.style.setProperty("--base-scale", savedScale);
  document.querySelectorAll(".js-scale-btn").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.scale === savedScale);
    btn.addEventListener("click", () => {
      const sc = btn.dataset.scale;
      document.documentElement.style.setProperty("--base-scale", sc);
      localStorage.setItem(SCALE_KEY, sc);
      document.querySelectorAll(".js-scale-btn").forEach((b) => b.classList.remove("is-active"));
      btn.classList.add("is-active");
    });
  });

  // Global Sender Mode Switcher (President Full / President Short / Tomita)
  document.querySelectorAll(".js-sender-btn").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.sender === globalSender);
    btn.addEventListener("click", () => {
      globalSender = btn.dataset.sender;
      localStorage.setItem(SENDER_KEY, globalSender);
      Object.keys(savedState).forEach((k) => {
        if (savedState[k] && !savedState[k].customText) {
          savedState[k].dmMode = "";
        }
      });
      saveState();
      document.querySelectorAll(".js-sender-btn").forEach((b) => b.classList.remove("is-active"));
      btn.classList.add("is-active");
      renderStores(false);
      const labelMap = {
        president_full: "👑 社長（代表 今田）丁寧版",
        president_short: "📱 社長（代表 今田）短縮版",
        tomita: "🏃 営業担当（富田）名義"
      };
      showToast("✉️ 全カードのDM文面を『" + (labelMap[globalSender] || "") + "』に切り替えました！");
    });
  });

  let toastTimer = null;
  function showToast(msg) {
    const el = document.getElementById("toast");
    if (!el) return;
    el.textContent = msg;
    el.classList.add("is-visible");
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.classList.remove("is-visible");
    }, 3600);
  }

  function copyText(text, successMsg) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => {
        showToast(successMsg);
      }).catch(() => fallbackCopy(text, successMsg));
    } else {
      fallbackCopy(text, successMsg);
    }
  }

  function fallbackCopy(text, successMsg) {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    try {
      document.execCommand("copy");
      showToast(successMsg);
    } catch (e) {}
    document.body.removeChild(ta);
  }

  function getStoreState(handle) {
    return savedState[handle] || { status: "未送信", memo: "", dmMode: "", customText: "" };
  }

  function getMessageForMode(s, mode) {
    if (mode === "president_short") return s.dmMessageShort || s.dmMessagePresident;
    if (mode === "tomita") return s.dmMessageTomita || s.dmMessageShort || s.dmMessagePresident;
    return s.dmMessagePresident;
  }

  function initStaticCounts() {
    const total = stores.length;
    const elHeroCount = document.getElementById("hero-total-count");
    if (elHeroCount) elHeroCount.textContent = total;
    const elLeadCount = document.getElementById("lead-total-count");
    if (elLeadCount) elLeadCount.textContent = total;

    const cSushi = catCounts["🍣 本格寿司・鮨割烹"] || 0;
    const cIzakaya = catCounts["🍶 高単価海鮮居酒屋・炉端・魚割烹"] || 0;
    const cTempura = catCounts["🍤 天ぷら・海鮮ビストロ・蕎麦割烹"] || 0;
    const cKansai = regionCounts["関西（大阪本社・近畿圏）"] || 0;

    document.getElementById("kpi-total").textContent = total + " 店舗";
    document.getElementById("kpi-sushi").textContent = cSushi + " 店舗";
    document.getElementById("kpi-izakaya").textContent = cIzakaya + " 店舗";
    document.getElementById("kpi-tempura").textContent = cTempura + " 店舗";
    document.getElementById("kpi-kansai").textContent = cKansai + " 店舗";

    // Update filter pill labels dynamically with exact counts
    document.querySelectorAll("#cat-filters .pill-btn").forEach((btn) => {
      const cat = btn.dataset.cat;
      if (cat === "ALL") btn.textContent = "すべての業態（" + total + "店舗）";
      else if (catCounts[cat] !== undefined) btn.textContent = cat + "（" + catCounts[cat] + "店舗）";
    });

    document.querySelectorAll("#region-filters .pill-btn").forEach((btn) => {
      const reg = btn.dataset.region;
      if (reg === "ALL") btn.textContent = "全国すべて（47都道府県・" + total + "店）";
      else if (regionCounts[reg] !== undefined) {
        const prefix = btn.dataset.label || reg;
        btn.textContent = prefix + "（" + regionCounts[reg] + "店）";
      }
    });
  }

  function updateKPIs() {
    let sentCount = 0;
    stores.forEach((s) => {
      const st = getStoreState(s.instagramHandle);
      if (st.status && st.status !== "未送信") sentCount++;
    });
    document.getElementById("kpi-sent").textContent = sentCount + " / " + stores.length;
  }

  function renderPrefButtons() {
    const wrap = document.getElementById("pref-filters");
    wrap.innerHTML = "";

    const allBtn = document.createElement("button");
    allBtn.type = "button";
    allBtn.className = "pref-btn" + (currentPref === "ALL" ? " is-active" : "");
    allBtn.textContent = "全47都道府県 (" + stores.length + ")";
    allBtn.addEventListener("click", () => {
      currentPref = "ALL";
      visibleLimit = PAGE_SIZE;
      renderPrefButtons();
      renderStores(false);
    });
    wrap.appendChild(allBtn);

    ALL_47.forEach((p) => {
      const cnt = prefCounts[p] || 0;
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "pref-btn" + (currentPref === p ? " is-active" : "");
      btn.textContent = p + " (" + cnt + ")";
      btn.addEventListener("click", () => {
        currentPref = p;
        currentRegion = "ALL";
        visibleLimit = PAGE_SIZE;
        document.querySelectorAll("#region-filters .pill-btn").forEach((b) => {
          b.classList.toggle("is-active", b.dataset.region === "ALL");
        });
        renderPrefButtons();
        renderStores(false);
      });
      wrap.appendChild(btn);
    });
  }

  function getCatBadgeClass(cat) {
    if (cat.includes("居酒屋")) return "badge-cat-izakaya";
    if (cat.includes("天ぷら")) return "badge-cat-tempura";
    return "badge-cat-sushi";
  }

  function renderStores(keepScroll) {
    const container = document.getElementById("stores-container");
    const loadMoreWrap = document.getElementById("load-more-wrap");
    if (!keepScroll) {
      container.innerHTML = "";
    } else {
      container.innerHTML = "";
    }

    const q = searchQuery.trim().toLowerCase();
    const filtered = stores.filter((s) => {
      if (currentCat !== "ALL" && s.category !== currentCat) return false;
      if (currentRegion !== "ALL" && s.regionBlock !== currentRegion) return false;
      if (currentPref !== "ALL" && s.prefecture !== currentPref) return false;

      const st = getStoreState(s.instagramHandle);
      if (currentFish === "UNSENT") {
        if (st.status && st.status !== "未送信") return false;
      } else if (currentFish === "SENT") {
        if (!st.status || st.status === "未送信") return false;
      } else if (currentFish !== "ALL") {
        const hooks = (s.hookProducts || []).join(" ") + " " + (s.hookSummary || "");
        if (!hooks.includes(currentFish)) return false;
      }
      if (q) {
        const hay = [
          s.name, s.prefecture, s.cityArea, s.regionBlock, s.category,
          s.instagramHandle, s.specialtyAndFeature, s.hookSummary, s.address, s.station
        ].join(" ").toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const filterSummary = [];
    if (currentCat !== "ALL") filterSummary.push(currentCat);
    if (currentRegion !== "ALL") filterSummary.push(currentRegion);
    if (currentPref !== "ALL") filterSummary.push(currentPref);
    if (currentFish !== "ALL") filterSummary.push(currentFish);

    const shownSlice = filtered.slice(0, visibleLimit);
    document.getElementById("result-count-text").textContent =
      "該当：" + filtered.length + " 店舗（現在 " + shownSlice.length + " 店舗を表示中 ／ 全 " + stores.length + " 店舗）" +
      (filterSummary.length ? " ｜ 条件：" + filterSummary.join(" × ") : "");

    const frag = document.createDocumentFragment();

    shownSlice.forEach((s) => {
      const key = s.instagramHandle;
      const st = getStoreState(key);
      const activeMode = st.dmMode || globalSender;
      const isOsaka = s.prefecture === "大阪府";
      const isSent = st.status && st.status !== "未送信";

      const card = document.createElement("article");
      card.className = "store-card" + (isOsaka ? " is-osaka" : "") + (isSent ? " is-sent" : "");

      // Header
      const header = document.createElement("div");
      header.className = "store-header";

      const titleWrap = document.createElement("div");
      titleWrap.className = "store-title-wrap";

      const badges = document.createElement("div");
      badges.className = "store-badges";

      const bNo = document.createElement("span");
      bNo.className = "badge badge-no";
      bNo.textContent = "No." + s.id;
      badges.appendChild(bNo);

      const bRank = document.createElement("span");
      bRank.className = "badge " + (s.rank === "S" ? "badge-rank-s" : "badge-rank-a");
      bRank.textContent = s.rank === "S" ? "★ 最優先 Sランク" : "◎ 有望 Aランク";
      badges.appendChild(bRank);

      const bCat = document.createElement("span");
      bCat.className = "badge " + getCatBadgeClass(s.category || "");
      bCat.textContent = s.category || "🍣 本格寿司・鮨割烹";
      badges.appendChild(bCat);

      const bZone = document.createElement("span");
      bZone.className = "badge badge-zone";
      bZone.textContent = "📍 " + s.prefecture + "｜" + s.cityArea;
      badges.appendChild(bZone);

      if (isOsaka) {
        const bOsaka = document.createElement("span");
        bOsaka.className = "badge badge-osaka-direct";
        bOsaka.textContent = "🏠 大阪本社・定期便＆お試しセット直轄圏";
        badges.appendChild(bOsaka);
      }

      titleWrap.appendChild(badges);

      const h3 = document.createElement("h3");
      h3.className = "store-name";
      h3.textContent = s.name;
      titleWrap.appendChild(h3);

      const meta = document.createElement("div");
      meta.className = "store-meta";
      meta.textContent = "💺 " + s.seatsAndStyle + " ｜ 💰 客単価：" + s.priceRange + " ｜ 🚉 " + s.station;
      titleWrap.appendChild(meta);

      header.appendChild(titleWrap);

      // Instagram Handle Box
      const igBox = document.createElement("div");
      igBox.className = "ig-box";
      const igLbl = document.createElement("span");
      igLbl.className = "ig-box-label";
      igLbl.textContent = "📷 公式Instagramアカウント";
      const igHandle = document.createElement("div");
      igHandle.className = "ig-handle-text";
      igHandle.textContent = s.instagramHandle;
      igBox.appendChild(igLbl);
      igBox.appendChild(igHandle);
      header.appendChild(igBox);

      card.appendChild(header);

      // Body Grid
      const bodyGrid = document.createElement("div");
      bodyGrid.className = "store-body-grid";

      // Left Info Column
      const infoCol = document.createElement("div");
      infoCol.className = "info-section";

      const t1 = document.createElement("h4");
      t1.className = "info-block-title";
      t1.textContent = "🍽️ お店の特徴・看板魚料理（なぜファインアトラスが刺さるか）";
      infoCol.appendChild(t1);

      const p1 = document.createElement("p");
      p1.className = "info-text";
      p1.textContent = s.specialtyAndFeature;
      infoCol.appendChild(p1);

      const t2 = document.createElement("h4");
      t2.className = "info-block-title";
      t2.textContent = "🐟 ご提案におすすめの主力商材";
      infoCol.appendChild(t2);

      const hookWrap = document.createElement("div");
      hookWrap.className = "hook-tags";
      (s.hookProducts || []).forEach((hp) => {
        const tag = document.createElement("span");
        tag.className = "hook-tag";
        tag.textContent = hp;
        hookWrap.appendChild(tag);
      });
      infoCol.appendChild(hookWrap);

      const p2 = document.createElement("p");
      p2.className = "info-text";
      p2.style.fontWeight = "700";
      p2.textContent = "💡 " + s.hookSummary;
      infoCol.appendChild(p2);

      const t3 = document.createElement("h4");
      t3.className = "info-block-title";
      t3.textContent = "🚚 配送・アプローチ区分 ＆ 連絡先";
      infoCol.appendChild(t3);

      const p3 = document.createElement("p");
      p3.className = "info-text";
      p3.style.marginBottom = "4px";
      p3.textContent = "📦 " + s.deliveryNote;
      infoCol.appendChild(p3);

      const p4 = document.createElement("p");
      p4.className = "info-text";
      p4.style.marginBottom = "4px";
      p4.textContent = "📍 " + s.address;
      infoCol.appendChild(p4);

      if (s.phone && /[0-9]/.test(s.phone)) {
        const telClean = s.phone.replace(/[^0-9+]/g, "");
        const telLink = document.createElement("a");
        telLink.href = "tel:" + telClean;
        telLink.className = "tel-link-btn";
        telLink.textContent = "📞 電話発信：" + s.phone;
        infoCol.appendChild(telLink);
      }

      bodyGrid.appendChild(infoCol);

      // Right DM Column
      const dmCol = document.createElement("div");
      dmCol.className = "dm-section";

      const dmTop = document.createElement("div");
      const dmHeader = document.createElement("div");
      dmHeader.className = "dm-header-bar";

      const dmTitle = document.createElement("span");
      dmTitle.style.fontWeight = "900";
      dmTitle.style.color = "#0C2238";
      dmTitle.textContent = "✉️ ダイレクトメッセージ文面（その場で編集もできます）";
      dmHeader.appendChild(dmTitle);

      const modeTabs = document.createElement("div");
      modeTabs.className = "dm-mode-tabs";

      const btnPresFull = document.createElement("button");
      btnPresFull.type = "button";
      btnPresFull.className = "dm-tab-btn" + (activeMode === "president_full" ? " is-active" : "");
      btnPresFull.textContent = "👑 社長・丁寧版";

      const btnPresShort = document.createElement("button");
      btnPresShort.type = "button";
      btnPresShort.className = "dm-tab-btn" + (activeMode === "president_short" ? " is-active" : "");
      btnPresShort.textContent = "📱 社長・短縮版";

      const btnTomita = document.createElement("button");
      btnTomita.type = "button";
      btnTomita.className = "dm-tab-btn" + (activeMode === "tomita" ? " is-active" : "");
      btnTomita.textContent = "🏃 富田・営業版";

      modeTabs.appendChild(btnPresFull);
      modeTabs.appendChild(btnPresShort);
      modeTabs.appendChild(btnTomita);
      dmHeader.appendChild(modeTabs);
      dmTop.appendChild(dmHeader);

      const ta = document.createElement("textarea");
      ta.className = "dm-textarea";
      ta.value = st.customText || getMessageForMode(s, activeMode);

      function switchCardMode(newMode) {
        [btnPresFull, btnPresShort, btnTomita].forEach((b) => b.classList.remove("is-active"));
        if (newMode === "president_short") btnPresShort.classList.add("is-active");
        else if (newMode === "tomita") btnTomita.classList.add("is-active");
        else btnPresFull.classList.add("is-active");
        ta.value = getMessageForMode(s, newMode);
        savedState[key] = Object.assign(getStoreState(key), { dmMode: newMode, customText: "" });
        saveState();
      }

      btnPresFull.addEventListener("click", () => switchCardMode("president_full"));
      btnPresShort.addEventListener("click", () => switchCardMode("president_short"));
      btnTomita.addEventListener("click", () => switchCardMode("tomita"));

      ta.addEventListener("input", () => {
        savedState[key] = Object.assign(getStoreState(key), { customText: ta.value });
        saveState();
      });

      dmTop.appendChild(ta);
      dmCol.appendChild(dmTop);

      // Big Action Buttons
      const btnGrid = document.createElement("div");
      btnGrid.className = "action-btn-grid";

      const btnCopyAndOpen = document.createElement("button");
      btnCopyAndOpen.type = "button";
      btnCopyAndOpen.className = "btn-action-big btn-copy-open";
      btnCopyAndOpen.textContent = "🚀 ① DM文面をコピーして、そのままInstagramを開く（推奨）";
      btnCopyAndOpen.addEventListener("click", () => {
        copyText(ta.value, "✅ 「" + s.name + "」宛てのDM文面をコピーしました！開いたインスタ画面で貼り付けてください。");
        window.open(s.instagramUrl, "_blank", "noopener,noreferrer");
      });
      btnGrid.appendChild(btnCopyAndOpen);

      const btnCopyOnly = document.createElement("button");
      btnCopyOnly.type = "button";
      btnCopyOnly.className = "btn-action-big btn-copy-dm";
      btnCopyOnly.textContent = "📋 DM文面だけコピー";
      btnCopyOnly.addEventListener("click", () => {
        copyText(ta.value, "✅ 「" + s.name + "」宛てのDM文面をコピーしました！");
      });
      btnGrid.appendChild(btnCopyOnly);

      const btnOpenIg = document.createElement("a");
      btnOpenIg.href = s.instagramUrl;
      btnOpenIg.target = "_blank";
      btnOpenIg.rel = "noopener noreferrer";
      btnOpenIg.className = "btn-action-big btn-open-ig";
      btnOpenIg.textContent = "📷 Instagram (" + s.instagramHandle + ") を開く";
      btnGrid.appendChild(btnOpenIg);

      dmCol.appendChild(btnGrid);
      bodyGrid.appendChild(dmCol);
      card.appendChild(bodyGrid);

      // Footer Status & Memo
      const footer = document.createElement("div");
      footer.className = "store-footer";

      const statusGroup = document.createElement("div");
      statusGroup.className = "status-group";

      const statusLbl = document.createElement("strong");
      statusLbl.textContent = "📌 送信状況：";
      statusGroup.appendChild(statusLbl);

      const sel = document.createElement("select");
      sel.className = "status-select";
      [
        "未送信",
        "フォロー・いいね済",
        "DM送信済",
        "返信あり・サンプル希望",
        "お試しセット案内済",
        "商談・定期便検討",
        "見送り"
      ].forEach((optVal) => {
        const opt = document.createElement("option");
        opt.value = optVal;
        opt.textContent = optVal;
        if (st.status === optVal) opt.selected = true;
        sel.appendChild(opt);
      });

      sel.addEventListener("change", () => {
        savedState[key] = Object.assign(getStoreState(key), { status: sel.value });
        saveState();
        card.classList.toggle("is-sent", sel.value !== "未送信");
        showToast("📌 「" + s.name + "」の状況を『" + sel.value + "』に保存しました");
      });
      statusGroup.appendChild(sel);
      footer.appendChild(statusGroup);

      const memoInput = document.createElement("input");
      memoInput.type = "text";
      memoInput.className = "memo-input";
      memoInput.placeholder = "📝 社長・富田メモ（例：11/25 社長DM送信、穴子サンプル希望あり 等）";
      memoInput.value = st.memo || "";
      memoInput.addEventListener("input", () => {
        savedState[key] = Object.assign(getStoreState(key), { memo: memoInput.value });
        saveState();
      });
      footer.appendChild(memoInput);

      card.appendChild(footer);
      frag.appendChild(card);
    });

    container.appendChild(frag);

    // Load More Button
    loadMoreWrap.innerHTML = "";
    if (filtered.length > visibleLimit) {
      const remaining = filtered.length - visibleLimit;
      const btnMore = document.createElement("button");
      btnMore.type = "button";
      btnMore.className = "btn-load-more";
      btnMore.textContent = "👇 次の50店舗を表示する（残り " + remaining + " 店舗）";
      btnMore.addEventListener("click", () => {
        visibleLimit += PAGE_SIZE;
        renderStores(true);
      });
      loadMoreWrap.appendChild(btnMore);
    }
  }

  // Filter bindings
  document.querySelectorAll("#cat-filters .pill-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      currentCat = btn.dataset.cat;
      visibleLimit = PAGE_SIZE;
      document.querySelectorAll("#cat-filters .pill-btn").forEach((b) => b.classList.remove("is-active"));
      btn.classList.add("is-active");
      renderStores(false);
    });
  });

  document.querySelectorAll("#region-filters .pill-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      currentRegion = btn.dataset.region;
      currentPref = "ALL";
      visibleLimit = PAGE_SIZE;
      document.querySelectorAll("#region-filters .pill-btn").forEach((b) => b.classList.remove("is-active"));
      btn.classList.add("is-active");
      renderPrefButtons();
      renderStores(false);
    });
  });

  document.querySelectorAll("#fish-filters .pill-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      currentFish = btn.dataset.fish;
      visibleLimit = PAGE_SIZE;
      document.querySelectorAll("#fish-filters .pill-btn").forEach((b) => b.classList.remove("is-active"));
      btn.classList.add("is-active");
      renderStores(false);
    });
  });

  document.getElementById("search-input").addEventListener("input", (e) => {
    searchQuery = e.target.value || "";
    visibleLimit = PAGE_SIZE;
    renderStores(false);
  });

  document.getElementById("btn-reset-all").addEventListener("click", () => {
    currentCat = "ALL";
    currentRegion = "ALL";
    currentPref = "ALL";
    currentFish = "ALL";
    searchQuery = "";
    visibleLimit = PAGE_SIZE;
    document.getElementById("search-input").value = "";
    document.querySelectorAll("#cat-filters .pill-btn").forEach((b) => b.classList.toggle("is-active", b.dataset.cat === "ALL"));
    document.querySelectorAll("#region-filters .pill-btn").forEach((b) => b.classList.toggle("is-active", b.dataset.region === "ALL"));
    document.querySelectorAll("#fish-filters .pill-btn").forEach((b) => b.classList.toggle("is-active", b.dataset.fish === "ALL"));
    renderPrefButtons();
    renderStores(false);
  });

  // CSV export
  document.getElementById("btn-export-csv").addEventListener("click", () => {
    const headers = ["No", "店舗名", "ランク", "業態カテゴリ", "地域ブロック", "都道府県", "街エリア", "Instagram_ID", "Instagram_URL", "推奨商材", "電話番号", "住所", "DM送信状況", "メモ"];
    const rows = [headers.join(",")];
    stores.forEach((s) => {
      const st = getStoreState(s.instagramHandle);
      const cols = [
        s.id,
        s.name,
        s.rank,
        s.category,
        s.regionBlock,
        s.prefecture,
        s.cityArea,
        s.instagramHandle,
        s.instagramUrl,
        s.hookSummary,
        s.phone,
        s.address,
        st.status || "未送信",
        st.memo || ""
      ].map((v) => {
        let sVal = String(v || "");
        if (/^[=+\-@]/.test(sVal)) sVal = "'" + sVal;
        return '"' + sVal.replace(/"/g, '""') + '"';
      });
      rows.push(cols.join(","));
    });
    const bom = "\uFEFF";
    const blob = new Blob([bom + rows.join("\r\n")], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "ファインアトラス_全国47都道府県_インスタDM進捗記録.csv";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast("💾 全" + stores.length + "店舗のDM送信記録とメモをCSVファイルに保存しました！");
  });

  initStaticCounts();
  renderPrefButtons();
  updateKPIs();
  renderStores(false);
})();
