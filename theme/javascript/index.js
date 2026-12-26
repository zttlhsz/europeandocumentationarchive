import { loadExcel } from './app.js';
import { initSite } from './site.js';
import { initTheme } from './theme.js';

async function initApp() {
    try {
        const excel = await loadExcel();
        await initSite(excel);
        initTheme();
    } catch (error) {
        console.error(error);

        const app = document.getElementById('app');
        if (app) app.textContent = 'The application could not be loaded.';
    }
}

window.addEventListener('DOMContentLoaded', initApp);
