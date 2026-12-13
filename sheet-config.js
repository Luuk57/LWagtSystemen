// sheet-config.js
export const SHEET_CONFIG = {
  apiUrl: "https://script.google.com/macros/s/AKfycbyhPmdPzPM3H1Py_lfRQYjMDM7kReWmakYBpkKDEwwFJmLb0kk1v5bxDJBzIfCDkWA1IQ/exec"
};

export async function sheetList(sheetName) {
  const url = `${SHEET_CONFIG.apiUrl}?action=list&sheet=${encodeURIComponent(sheetName)}&_t=${Date.now()}`;
  const res = await fetch(url, { method: "GET" });
  const data = await res.json();
  if (!data.ok) throw new Error(data.error || "Fout bij ophalen uit Google Sheet");
  return data.rows || [];
}

export async function sheetAdd(sheetName, rowData) {
  const res = await fetch(SHEET_CONFIG.apiUrl, {
    method: "POST",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body: JSON.stringify({
      action: "add",
      sheet: sheetName,
      data: rowData
    })
  });
  const data = await res.json();
  if (!data.ok) throw new Error(data.error || "Fout bij opslaan in Google Sheet");
  return data.row;
}

export async function sheetDelete(sheetName, id) {
  const res = await fetch(SHEET_CONFIG.apiUrl, {
    method: "POST",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body: JSON.stringify({
      action: "delete",
      sheet: sheetName,
      id: id
    })
  });
  const data = await res.json();
  if (!data.ok) throw new Error(data.error || "Fout bij verwijderen in Google Sheet");
  return data.deleted;
}
