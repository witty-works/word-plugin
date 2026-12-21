import { enableProdMode, provideZoneChangeDetection } from '@angular/core';
import { platformBrowser } from '@angular/platform-browser';

import { AppModule } from './app/app.module';
import { environment } from './environments/environment';
import './sentry';

if (environment.production) {
  enableProdMode();
}

Office.initialize = () => {
  // Bootstrap the app
  platformBrowser()
    .bootstrapModule(AppModule, { applicationProviders: [provideZoneChangeDetection()], })
    .catch(error => console.error(error));
};
