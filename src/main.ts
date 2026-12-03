import { createApp } from 'vue';
import { createPinia } from 'pinia';
import App from './App.vue';
import 'jsuites/dist/jsuites.css';
import 'jspreadsheet-ce/dist/jspreadsheet.css';
import './styles/main.css';

async function bootstrap(): Promise<void> {
  if (import.meta.env.DEV) {
    const params = new URLSearchParams(window.location.search);
    if (params.has('mockTauri')) {
      await import('./dev/mockTauri');
    }
  }

  const app = createApp(App);
  app.use(createPinia());
  app.mount('#app');
}

void bootstrap();