importScripts("https://cdn.jsdelivr.net/pyodide/v0.26.4/full/pyodide.js");

let pyodideReadyPromise = null;

async function initPyodideEngine() {
  self.postMessage({ type: "status", text: "Pyodide WebAssembly 런타임 다운로드 중..." });
  const pyodide = await loadPyodide();

  self.postMessage({ type: "status", text: "수치해석 패키지(numpy, micropip) 로드 중..." });
  await pyodide.loadPackage(["numpy", "micropip"]);

  self.postMessage({ type: "status", text: "엑셀 파싱 라이브러리(openpyxl) 설치 중..." });
  const micropip = pyodide.pyimport("micropip");
  await micropip.install("openpyxl");

  self.postMessage({ type: "status", text: "산업연관분석 모듈(model.py) 로드 중..." });
  const modelResp = await fetch("./model.py");
  if (!modelResp.ok) {
    throw new Error("model.py 파일을 불러오지 못했습니다.");
  }
  const modelCode = await modelResp.text();
  pyodide.FS.writeFile("model.py", modelCode);
  await pyodide.runPythonAsync("import model");

  return pyodide;
}

self.onmessage = async (event) => {
  const { id, action, payload } = event.data;

  try {
    if (!pyodideReadyPromise) {
      pyodideReadyPromise = initPyodideEngine();
    }
    const pyodide = await pyodideReadyPromise;

    if (action === "init") {
      self.postMessage({ id, ok: true, result: "ready" });
      return;
    }

    if (action === "load_excel") {
      const uint8 = new Uint8Array(payload.buffer);
      pyodide.FS.writeFile("/input_io.xlsx", uint8);
      pyodide.globals.set("arg_filename", payload.filename);
      const resJson = await pyodide.runPythonAsync(
        `model.load_workbook_from_path("/input_io.xlsx", arg_filename)`
      );
      self.postMessage({ id, ok: true, result: JSON.parse(resJson) });
      return;
    }

    if (action === "preview_sheet") {
      pyodide.globals.set("arg_sheet", payload.sheetName);
      const resJson = await pyodide.runPythonAsync(
        `model.get_sheet_preview(arg_sheet)`
      );
      self.postMessage({ id, ok: true, result: JSON.parse(resJson) });
      return;
    }

    if (action === "sector_detail") {
      pyodide.globals.set("arg_code", payload.code);
      const resJson = await pyodide.runPythonAsync(
        `model.get_sector_profile(arg_code)`
      );
      self.postMessage({ id, ok: true, result: JSON.parse(resJson) });
      return;
    }

    if (action === "simulate_single") {
      pyodide.globals.set("arg_code", payload.code);
      pyodide.globals.set("arg_amount", Number(payload.amount));
      pyodide.globals.set("arg_mode", payload.mode);
      const resJson = await pyodide.runPythonAsync(
        `model.simulate_single_shock(arg_code, arg_amount, arg_mode)`
      );
      self.postMessage({ id, ok: true, result: JSON.parse(resJson) });
      return;
    }

    if (action === "simulate_multi") {
      pyodide.globals.set("arg_items_json", JSON.stringify(payload.items));
      const resJson = await pyodide.runPythonAsync(
        `model.simulate_multi_shock(arg_items_json)`
      );
      self.postMessage({ id, ok: true, result: JSON.parse(resJson) });
      return;
    }

    if (action === "linkage_ranking") {
      const resJson = await pyodide.runPythonAsync(
        `model.get_linkage_ranking()`
      );
      self.postMessage({ id, ok: true, result: JSON.parse(resJson) });
      return;
    }

    throw new Error(`알 수 없는 요청: ${action}`);
  } catch (err) {
    self.postMessage({ id, ok: false, error: err.message || String(err) });
  }
};
