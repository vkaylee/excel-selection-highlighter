/* global Office, Excel */

const state = {
  enabled: true,
  selectionColor: '#fff2cc',
  rowColor: '#e2f0d9',
  columnColor: '#ddebf7',
  previous: null,
};

function setStatus(message, error = false) {
  const status = document.getElementById('status');
  status.textContent = message;
  status.classList.toggle('error', error);
}

function hexToExcelColor(hex) {
  return hex.replace('#', '').toUpperCase();
}

async function clearPrevious() {
  if (!state.previous) return;
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItemOrNullObject(state.previous.sheetName);
    sheet.load('isNullObject');
    await context.sync();
    if (sheet.isNullObject) return;
    const previous = sheet.getRange(state.previous.address);
    previous.format.fill.clear();
    await context.sync();
  });
  state.previous = null;
}

async function highlightSelection(event) {
  if (!state.enabled) return;
  try {
    await clearPrevious();
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const selected = sheet.getRange(event.address);
      selected.load('address');
      sheet.load('name');
      await context.sync();

      selected.getEntireRow().format.fill.color = hexToExcelColor(state.rowColor);
      selected.getEntireColumn().format.fill.color = hexToExcelColor(state.columnColor);
      selected.format.fill.color = hexToExcelColor(state.selectionColor);
      await context.sync();

      state.previous = { sheetName: sheet.name, address: selected.address };
    });
    setStatus('Đã tô nổi bật vùng đang chọn.');
  } catch (error) {
    setStatus(error.message || 'Không thể tô nổi bật vùng chọn.', true);
  }
}

async function clearHighlight() {
  try {
    await clearPrevious();
    setStatus('Đã xóa tô nổi bật.');
  } catch (error) {
    setStatus(error.message || 'Không thể xóa tô nổi bật.', true);
  }
}

function bindControls() {
  document.getElementById('enabled').addEventListener('change', (event) => {
    state.enabled = event.target.checked;
    if (!state.enabled) clearHighlight();
  });
  for (const key of ['selectionColor', 'rowColor', 'columnColor']) {
    document.getElementById(key).addEventListener('input', (event) => {
      state[key] = event.target.value;
    });
  }
  document.getElementById('clear').addEventListener('click', clearHighlight);
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Excel) {
    setStatus('Mở trong Excel để sử dụng.', true);
    return;
  }
  bindControls();
  Office.context.document.addHandlerAsync(
    Office.EventType.DocumentSelectionChanged,
    highlightSelection,
    (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        setStatus(result.error.message, true);
      }
    },
  );
});
