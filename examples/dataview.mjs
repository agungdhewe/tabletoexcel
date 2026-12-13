import { tableToExcel } from '../dist/tableToExcel.mjs';

const exportBtn = document.getElementById('btn-export-dataview');

if (exportBtn) {
    exportBtn.addEventListener('click', async () => {
        exportBtn.disabled = true;
        const originalText = exportBtn.textContent;
        exportBtn.textContent = 'Exporting...';

        try {
            await tableToExcel('#tbl_dataview');
        } catch (err) {
            console.error('Failed to export DataView:', err);
            alert('Gagal mengekspor data: ' + err.message);
        } finally {
            exportBtn.disabled = false;
            exportBtn.textContent = originalText;
        }
    });
}
