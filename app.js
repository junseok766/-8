const worker = new Worker("./worker.js");
let msgSeq = 0;
const pending = new Map();

let allSectors = [];
let multiBasket = [];

function callWorker(action, payload = {}, transfer = []) {
  return new Promise((resolve, reject) => {
    const id = ++msgSeq;
    pending.set(id, { resolve, reject });
    worker.postMessage({ id, action, payload }, transfer);
  });
}

worker.onmessage = (e) => {
  const { type, id, ok, result, error, text } = e.data;
  if (type === "status") {
    document.getElementById("status-text").textContent = text;
    return;
  }
  const req = pending.get(id);
  if (!req) return;
  pending.delete(id);
  if (ok) req.resolve(result);
  else req.reject(new Error(error));
};

function fmtNum(num, digits = 0) {
  if (num === null || num === undefined || Number.isNaN(num)) return "-";
  return Number(num).toLocaleString("ko-KR", {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
  });
}

function fmtMillionToEok(millionVal) {
  const eok = millionVal / 100;
  if (Math.abs(eok) >= 10000) {
    return `${fmtNum(eok / 10000, 2)}조 원`;
  }
  return `${fmtNum(eok, 1)}억 원`;
}

// 1. Pyodide 엔진 초기화
(async function boot() {
  try {
    await callWorker("init");
    const badge = document.querySelector("#pyodide-status .badge");
    badge.className = "badge badge-ready";
    badge.textContent = "준비 완료";
    document.getElementById("status-text").textContent =
      "Python 수치해석 엔진 준비 완료. 기본 자료 또는 로컬 엑셀 파일을 불러오세요.";
    document.getElementById("btn-load-preset").disabled = false;
    document.getElementById("btn-load-file").disabled = false;
  } catch (err) {
    document.getElementById("status-text").textContent = "엔진 초기화 실패: " + err.message;
  }
})();

// 2. 자료 불러오기 공통 처리
async function handleLoadBuffer(arrayBuffer, filename) {
  const statusText = document.getElementById("status-text");
  statusText.textContent = `'${filename}' 파싱 및 레온티에프 역행렬 연산 중...`;
  document.getElementById("btn-load-preset").disabled = true;
  document.getElementById("btn-load-file").disabled = true;

  try {
    const info = await callWorker(
      "load_excel",
      { buffer: arrayBuffer, filename },
      [arrayBuffer]
    );

    allSectors = info.sectors;
    multiBasket = [];
    renderMultiBasket();

    const metaBox = document.getElementById("dataset-meta");
    metaBox.classList.remove("hidden");
    metaBox.innerHTML = `
      <strong>로딩 완료:</strong> ${info.filename} &nbsp;|&nbsp;
      <strong>분류 체계:</strong> ${info.level_label} &nbsp;|&nbsp;
      <strong>총산출 합계:</strong> ${fmtNum(info.total_economy_output)} 백만 원 (${fmtMillionToEok(info.total_economy_output)}) &nbsp;|&nbsp;
      <strong>부가가치 합계:</strong> ${fmtNum(info.total_economy_va)} 백만 원 (${fmtMillionToEok(info.total_economy_va)})
    `;

    const sheetSel = document.getElementById("sheet-select");
    sheetSel.innerHTML = info.sheets
      .map((s) => `<option value="${s}">${s}</option>`)
      .join("");
    await loadSheetPreview(info.sheets[0]);

    const optionsHtml = allSectors
      .map((s) => `<option value="${s.code}">[${s.code}] ${s.name}</option>`)
      .join("");
    document.getElementById("sim-sector-select").innerHTML = optionsHtml;
    document.getElementById("multi-sector-add").innerHTML = optionsHtml;

    renderSectorList("");
    if (allSectors.length > 0) {
      await showSectorDetail(allSectors[0].code);
    }

    document.getElementById("explorer-section").classList.remove("disabled-section");
    document.getElementById("sim-section").classList.remove("disabled-section");
    statusText.textContent = `자료 로딩 완료 (${info.level_label}, 총 ${info.sheets.length}개 시트 인식됨)`;
  } catch (err) {
    alert("자료 불러오기 오류:\n" + err.message);
    statusText.textContent = "자료 로딩 실패: " + err.message;
  } finally {
    document.getElementById("btn-load-preset").disabled = false;
    document.getElementById("btn-load-file").disabled = false;
  }
}

document.getElementById("btn-load-preset").addEventListener("click", async () => {
  const path = document.getElementById("preset-select").value;
  try {
    document.getElementById("status-text").textContent = `${path} 다운로드 중...`;
    const resp = await fetch(path);
    if (!resp.ok) {
      throw new Error(
        `서버에서 파일을 찾지 못했습니다 (HTTP ${resp.status}). 저장소의 data/ 폴더에 파일이 업로드되어 있는지 확인하세요.`
      );
    }
    const buf = await resp.arrayBuffer();
    await handleLoadBuffer(buf, path.split("/").pop());
  } catch (err) {
    alert("기본 자료 불러오기 실패:\n" + err.message);
  }
});

document.getElementById("btn-load-file").addEventListener("click", async () => {
  const input = document.getElementById("file-input");
  if (!input.files || input.files.length === 0) {
    alert("먼저 엑셀(.xlsx) 파일을 선택해 주세요.");
    return;
  }
  const file = input.files[0];
  const buf = await file.arrayBuffer();
  await handleLoadBuffer(buf, file.name);
});

async function loadSheetPreview(sheetName) {
  const data = await callWorker("preview_sheet", { sheetName });
  const rows = data.rows || [];
  if (rows.length === 0) {
    document.getElementById("sheet-preview-table").innerHTML = "<p>표시할 데이터가 없습니다.</p>";
    return;
  }
  let html = `<table class="data-table"><tbody>`;
  rows.forEach((r, idx) => {
    html += "<tr>";
    r.forEach((cell) => {
      const tag = idx < 6 ? "th" : "td";
      html += `<${tag}>${cell}</${tag}>`;
    });
    html += "</tr>";
  });
  html += "</tbody></table>";
  document.getElementById("sheet-preview-table").innerHTML = html;
}

document.getElementById("sheet-select").addEventListener("change", (e) => {
  loadSheetPreview(e.target.value);
});

function renderSectorList(keyword) {
  const kw = keyword.trim().toLowerCase();
  const filtered = kw
    ? allSectors.filter(
        (s) => s.code.toLowerCase().includes(kw) || s.name.toLowerCase().includes(kw)
      )
    : allSectors;

  document.getElementById("sector-count").textContent = filtered.length;
  const ul = document.getElementById("sector-list");
  ul.innerHTML = filtered
    .map(
      (s) =>
        `<li data-code="${s.code}"><span class="code-pill">${s.code}</span><span>${s.name}</span></li>`
    )
    .join("");
}

document.getElementById("sector-search").addEventListener("input", (e) => {
  renderSectorList(e.target.value);
});

document.getElementById("sector-list").addEventListener("click", async (e) => {
  const li = e.target.closest("li");
  if (!li) return;
  document.querySelectorAll("#sector-list li").forEach((el) => el.classList.remove("active"));
  li.classList.add("active");
  await showSectorDetail(li.dataset.code);
});

async function showSectorDetail(code) {
  const d = await callWorker("sector_detail", { code });
  const container = document.getElementById("sector-profile");

  const inRows = d.top_inputs
    .map(
      (x) =>
        `<tr><td>${x.code}</td><td>${x.name}</td><td class="num">${fmtNum(x.amount)}</td><td class="num">${fmtNum(x.coef, 4)}</td></tr>`
    )
    .join("");

  const outRows = d.top_outputs
    .map(
      (x) =>
        `<tr><td>${x.code}</td><td>${x.name}</td><td class="num">${fmtNum(x.amount)}</td></tr>`
    )
    .join("");

  container.innerHTML = `
    <h3>[${d.code}] ${d.name}</h3>
    <div class="kpi-grid">
      <div class="kpi-card">
        <div class="kpi-title">총산출액</div>
        <div class="kpi-val">${fmtNum(d.total_output)}</div>
        <div class="kpi-unit">백만 원 (${fmtMillionToEok(d.total_output)})</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">부가가치계 (부가가치율)</div>
        <div class="kpi-val">${fmtNum(d.value_added)}</div>
        <div class="kpi-unit">백만 원 (${fmtNum(d.va_ratio_pct, 2)}%)</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">국산화율 (자급률)</div>
        <div class="kpi-val">${fmtNum(d.dom_supply_ratio_pct, 2)}%</div>
        <div class="kpi-unit">수출 ${fmtNum(d.exports)} / 수입 ${fmtNum(d.imports)} 백만원</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">생산유발계수 (열합)</div>
        <div class="kpi-val">${fmtNum(d.prod_multiplier, 4)}</div>
        <div class="kpi-unit">무단위 지수 (1단위당 유발액)</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">부가가치유발계수</div>
        <div class="kpi-val">${fmtNum(d.va_multiplier, 4)}</div>
        <div class="kpi-unit">무단위 지수</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">영향력 / 감응도 계수</div>
        <div class="kpi-val">${fmtNum(d.power_disp, 3)} / ${fmtNum(d.sens_disp, 3)}</div>
        <div class="kpi-unit">전산업 평균 = 1.000</div>
      </div>
    </div>

    <h4>주요 국산 중간재 투입처 TOP 5 (후방연쇄, 단위: 백만 원)</h4>
    <table class="data-table">
      <thead><tr><th>코드</th><th>투입 상품명</th><th class="num">투입액(백만원)</th><th class="num">국산투입계수</th></tr></thead>
      <tbody>${inRows || '<tr><td colspan="4">중간투입 내역 없음</td></tr>'}</tbody>
    </table>

    <h4>주요 국산 중간재 수요처 TOP 5 (전방연쇄, 단위: 백만 원)</h4>
    <table class="data-table">
      <thead><tr><th>코드</th><th>수요 산업명</th><th class="num">배분액(백만원)</th></tr></thead>
      <tbody>${outRows || '<tr><td colspan="3">중간수요 배분 내역 없음</td></tr>'}</tbody>
    </table>
  `;
}

document.querySelectorAll(".tab-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
    document.querySelectorAll(".tab-panel").forEach((p) => p.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById(btn.dataset.tab).classList.add("active");
  });
});

document.getElementById("sim-shock-amount").addEventListener("input", (e) => {
  const val = Number(e.target.value || 0);
  document.getElementById("shock-krw-hint").textContent = `= ${fmtMillionToEok(val)}`;
});

function renderImpactResult(res, targetEl) {
  const rowsHtml = res.breakdown
    .map(
      (r, idx) => `
      <tr>
        <td>${idx + 1}</td>
        <td>${r.code}</td>
        <td>${r.name}</td>
        <td class="num">${fmtNum(r.prod_effect, 1)}</td>
        <td class="num">${fmtNum(r.va_effect, 1)}</td>
        <td class="num">${fmtNum(r.imp_effect, 1)}</td>
      </tr>`
    )
    .join("");

  targetEl.innerHTML = `
    <div class="kpi-grid">
      <div class="kpi-card">
        <div class="kpi-title">총 최종수요 충격액</div>
        <div class="kpi-val">${fmtNum(res.total_shock)}</div>
        <div class="kpi-unit">백만 원 (${fmtMillionToEok(res.total_shock)})</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">총 생산유발액 (유발계수)</div>
        <div class="kpi-val">${fmtNum(res.total_prod_effect, 1)}</div>
        <div class="kpi-unit">백만 원 (계수: ${fmtNum(res.eff_prod_mult, 4)})</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">총 부가가치유발액 (유발계수)</div>
        <div class="kpi-val">${fmtNum(res.total_va_effect, 1)}</div>
        <div class="kpi-unit">백만 원 (계수: ${fmtNum(res.eff_va_mult, 4)})</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-title">총 수입유발액 (유발계수)</div>
        <div class="kpi-val">${fmtNum(res.total_imp_effect, 1)}</div>
        <div class="kpi-unit">백만 원 (계수: ${fmtNum(res.eff_imp_mult, 4)})</div>
      </div>
    </div>
    <h4>파급효과 상위 20개 산업 부문 내역 (단위: 백만 원)</h4>
    <table class="data-table">
      <thead>
        <tr>
          <th>순위</th>
          <th>코드</th>
          <th>산업 부문명</th>
          <th class="num">생산유발액(백만원)</th>
          <th class="num">부가가치유발액(백만원)</th>
          <th class="num">수입유발액(백만원)</th>
        </tr>
      </thead>
      <tbody>${rowsHtml}</tbody>
    </table>
  `;
}

document.getElementById("btn-run-single").addEventListener("click", async () => {
  const code = document.getElementById("sim-sector-select").value;
  const amount = Number(document.getElementById("sim-shock-amount").value);
  const mode = document.getElementById("sim-shock-type").value;
  const res = await callWorker("simulate_single", { code, amount, mode });
  renderImpactResult(res, document.getElementById("single-result"));
});

function renderMultiBasket() {
  const tbody = document.querySelector("#multi-basket-table tbody");
  if (multiBasket.length === 0) {
    tbody.innerHTML = `<tr><td colspan="4" style="text-align:center;color:#64748b;">위에서 산업 부문과 충격 금액을 선택해 추가하세요.</td></tr>`;
    return;
  }
  tbody.innerHTML = multiBasket
    .map(
      (item, i) => `
      <tr>
        <td>${item.code}</td>
        <td>${item.name}</td>
        <td class="num">${fmtNum(item.amount)} (${fmtMillionToEok(item.amount)})</td>
        <td><button class="btn btn-secondary" onclick="removeBasketItem(${i})">삭제</button></td>
      </tr>`
    )
    .join("");
}

window.removeBasketItem = (idx) => {
  multiBasket.splice(idx, 1);
  renderMultiBasket();
};

document.getElementById("btn-add-scenario").addEventListener("click", () => {
  const sel = document.getElementById("multi-sector-add");
  const code = sel.value;
  const name = allSectors.find((s) => s.code === code)?.name || code;
  const amount = Number(document.getElementById("multi-amount-add").value || 0);
  if (amount === 0) return;
  multiBasket.push({ code, name, amount });
  renderMultiBasket();
});

document.getElementById("btn-run-multi").addEventListener("click", async () => {
  if (multiBasket.length === 0) {
    alert("최소 1개 이상의 투자 항목을 추가해 주세요.");
    return;
  }
  const res = await callWorker("simulate_multi", { items: multiBasket });
  renderImpactResult(res, document.getElementById("multi-result"));
});

document.getElementById("btn-run-linkage").addEventListener("click", async () => {
  const data = await callWorker("linkage_ranking");
  const rowsHtml = data.rows
    .map(
      (r, i) => `
      <tr>
        <td>${i + 1}</td>
        <td>${r.code}</td>
        <td>${r.name}</td>
        <td class="num">${fmtNum(r.prod_mult, 4)}</td>
        <td class="num">${fmtNum(r.va_mult, 4)}</td>
        <td class="num"><strong>${fmtNum(r.power_disp, 4)}</strong></td>
        <td class="num"><strong>${fmtNum(r.sens_disp, 4)}</strong></td>
        <td>${r.category}</td>
      </tr>`
    )
    .join("");

  document.getElementById("linkage-result").innerHTML = `
    <table class="data-table">
      <thead>
        <tr>
          <th>순위</th>
          <th>코드</th>
          <th>산업 부문명</th>
          <th class="num">생산유발계수</th>
          <th class="num">부가가치유발계수</th>
          <th class="num">영향력계수(후방)</th>
          <th class="num">감응도계수(전방)</th>
          <th>산업 유형 분류</th>
        </tr>
      </thead>
      <tbody>${rowsHtml}</tbody>
    </table>
  `;
});
