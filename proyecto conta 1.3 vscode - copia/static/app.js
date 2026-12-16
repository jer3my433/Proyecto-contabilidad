const fileInput = document.querySelector('#file');
const fileName = document.querySelector('#file-name');
const importForm = document.querySelector('#import-form');
const worksheetField = document.querySelector('#worksheet-field');
const worksheetSelect = document.querySelector('#worksheet');
const worksheetStatus = document.querySelector('#worksheet-status');
const themeToggle = document.querySelector('#theme-toggle');
const sectionSelect = document.querySelector('#section-select');

if (sectionSelect) {
  document.documentElement.classList.add(`section-${sectionSelect.value}`);
  const sections = ['resumen', 'inventario', 'importar', 'reportes'];
  document.querySelectorAll('nav a').forEach((link, index) => {
    if (sections[index]) link.href = `${sectionSelect.dataset.baseUrl}/${sections[index]}`;
  });
  sectionSelect.addEventListener('change', () => {
    window.location.href = `${sectionSelect.dataset.baseUrl}/${sectionSelect.value}`;
  });
}

fileInput?.addEventListener('change', () => {
  const selected = Array.from(fileInput.files || []);
  fileName.textContent = selected.length ? selected.map((file) => file.name).join(', ') : 'Suelta archivos aquí';
  worksheetField.hidden = true;
  worksheetSelect.required = false;
  worksheetSelect.replaceChildren(new Option('Selecciona la hoja que vas a valuar', ''));
  worksheetStatus.hidden = true;
  worksheetStatus.textContent = '';

  if (selected.length !== 1 || !selected[0].name.toLowerCase().endsWith('.xlsx')) return;

  worksheetStatus.hidden = false;
  worksheetStatus.textContent = 'Revisando las hojas del Excel…';
  const body = new FormData();
  body.append('file', selected[0]);
  fetch(importForm.dataset.sheetsUrl, {
    method: 'POST',
    headers: { 'X-CSRF-Token': importForm.querySelector('[name="csrf_token"]').value },
    body,
  }).then(async (response) => {
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || 'No se pudieron revisar las hojas del archivo.');
    const sheets = result.sheets || [];
    if (sheets.length === 1) {
      worksheetSelect.add(new Option(sheets[0].name, sheets[0].name, true, true));
    } else if (sheets.length > 1) {
      sheets.forEach((sheet) => {
        worksheetSelect.add(new Option(`${sheet.name} (${sheet.movements} movimientos)`, sheet.name));
      });
      worksheetField.hidden = false;
      worksheetSelect.required = true;
      worksheetStatus.textContent = 'Elige el ejercicio que quieres importar.';
      return;
    }
    worksheetStatus.hidden = true;
  }).catch((error) => {
    worksheetStatus.textContent = `No pude revisar las hojas: ${error.message}`;
  });
});

themeToggle?.addEventListener('click', () => {
  const next = document.documentElement.dataset.theme === 'paper' ? 'night' : 'paper';
  document.documentElement.dataset.theme = next;
  localStorage.setItem('stockline-theme', next);
});

const savedTheme = localStorage.getItem('stockline-theme');
if (savedTheme) document.documentElement.dataset.theme = savedTheme;
