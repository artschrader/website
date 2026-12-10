import { Component, OnInit, signal } from '@angular/core';
import type { AccountInfo, Configuration, PublicClientApplication } from '@azure/msal-browser';

interface MicrosoftAuthConfig {
  clientId: string;
  authority?: string;
}

function isMicrosoftAuthConfig(value: unknown): value is MicrosoftAuthConfig {
  return (
    typeof value === 'object' &&
    value !== null &&
    'clientId' in value &&
    typeof value.clientId === 'string' &&
    (!('authority' in value) || typeof value.authority === 'string')
  );
}

@Component({
  selector: 'app-root',
  styleUrl: './app.css',
  templateUrl: './app.html',
})
export class App implements OnInit {
  protected readonly account = signal<AccountInfo | null>(null);
  protected readonly authError = signal('');
  protected readonly currentYear = new Date().getFullYear();
  protected readonly isBusy = signal(false);
  protected readonly isConfigured = signal(false);
  protected readonly isReady = signal(false);

  private msalInstance: PublicClientApplication | null = null;

  async ngOnInit(): Promise<void> {
    try {
      const response = await fetch('auth-config.json');
      if (!response.ok) {
        throw new Error(`Could not load Microsoft sign-in settings (HTTP ${response.status}).`);
      }

      const config: unknown = await response.json();
      if (!isMicrosoftAuthConfig(config)) {
        throw new Error('Microsoft sign-in settings are invalid. Check public/auth-config.json.');
      }

      if (!config.clientId.trim()) {
        return;
      }

      const { BrowserCacheLocation, PublicClientApplication } = await import('@azure/msal-browser');
      const msalConfig: Configuration = {
        auth: {
          clientId: config.clientId.trim(),
          authority: config.authority || 'https://login.microsoftonline.com/consumers',
          redirectUri: window.location.origin,
        },
        cache: {
          cacheLocation: BrowserCacheLocation.SessionStorage,
        },
      };

      this.msalInstance = new PublicClientApplication(msalConfig);
      await this.msalInstance.initialize();
      await this.msalInstance.handleRedirectPromise();
      this.account.set(this.msalInstance.getAllAccounts()[0] ?? null);
      this.isConfigured.set(true);
    } catch (error) {
      this.authError.set(this.getErrorMessage(error));
    } finally {
      this.isReady.set(true);
    }
  }

  protected async signIn(): Promise<void> {
    if (!this.msalInstance || this.isBusy()) {
      return;
    }

    this.isBusy.set(true);
    this.authError.set('');

    try {
      const result = await this.msalInstance.loginPopup({
        scopes: ['openid', 'profile', 'email'],
      });
      this.account.set(result.account ?? this.msalInstance.getAllAccounts()[0] ?? null);
    } catch (error) {
      this.authError.set(this.getErrorMessage(error));
    } finally {
      this.isBusy.set(false);
    }
  }

  protected async signOut(): Promise<void> {
    if (!this.msalInstance || this.isBusy()) {
      return;
    }

    this.isBusy.set(true);
    this.authError.set('');

    try {
      await this.msalInstance.logoutPopup({ account: this.account() ?? undefined });
      this.account.set(null);
    } catch (error) {
      this.authError.set(this.getErrorMessage(error));
    } finally {
      this.isBusy.set(false);
    }
  }

  private getErrorMessage(error: unknown): string {
    return error instanceof Error ? error.message : 'Microsoft sign-in could not be completed.';
  }
}
