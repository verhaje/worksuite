/**
 * CastManager — singleton that manages the Google Cast sender SDK lifecycle.
 *
 * Usage:
 *   CastManager.getInstance().initialize();   // once, at app startup
 *   CastManager.getInstance().onStateChange = (connected, device) => { … };
 *   await CastManager.getInstance().requestSession();
 *   CastManager.getInstance().sendMessage({ type: 'CONTENT', … });
 *
 * Replace APP_ID with the application ID registered in the Google Cast SDK
 * Developer Console (cast.google.com/publish).  During local development you
 * may use chrome.cast.media.DEFAULT_MEDIA_RECEIVER_APP_ID ('CC1AD845') which
 * does NOT support custom messages — register your own app for production use.
 */

import { CAST_NAMESPACE } from './CastMessage';

// ── Minimal ambient declarations for the Cast sender SDK ──────────────────────
// The full types are available via @types/chromecast-caf-sender if preferred.

declare global {
  interface Window {
    /** Callback invoked by the Cast SDK once the script has loaded. */
    __onGCastApiAvailable?: (isAvailable: boolean) => void;
  }
}

interface CastContextOptions {
  receiverApplicationId: string;
  autoJoinPolicy: string;
}

interface CastSessionInstance {
  sendMessage(namespace: string, message: string): Promise<void>;
  addMessageListener(
    namespace: string,
    handler: (namespace: string, message: string) => void,
  ): void;
  removeMessageListener(
    namespace: string,
    handler: (namespace: string, message: string) => void,
  ): void;
  getDeviceName(): string;
}

interface CastContextInstance {
  setOptions(opts: CastContextOptions): void;
  requestSession(): Promise<void>;
  endCurrentSession(stopCasting: boolean): void;
  getCurrentSession(): CastSessionInstance | null;
  getCastState(): string;
  addEventListener(event: string, handler: (event: CastStateEvent) => void): void;
  removeEventListener(event: string, handler: (event: CastStateEvent) => void): void;
}

interface CastStateEvent {
  sessionState?: string;
  castState?: string;
}

// The global `cast` namespace injected by the sender SDK script.
declare const cast: {
  framework: {
    CastContext: { getInstance(): CastContextInstance };
    CastContextEventType: {
      SESSION_STATE_CHANGED: string;
      CAST_STATE_CHANGED: string;
    };
    SessionState: {
      SESSION_STARTED: string;
      SESSION_RESUMED: string;
      SESSION_ENDED: string;
      SESSION_ENDING: string;
    };
    CastState: {
      CONNECTED: string;
    };
  };
};

// ── Public API types ──────────────────────────────────────────────────────────

export type CastStateChangeHandler = (connected: boolean, deviceName: string) => void;

// ── CastManager ───────────────────────────────────────────────────────────────

export class CastManager {
  /**
   * Your Cast Application ID registered at cast.google.com/publish.
   * Replace with your own ID before deploying to production.
   */
  static readonly APP_ID = 'YOUR_CAST_APP_ID';
  static readonly NAMESPACE = CAST_NAMESPACE;

  private static _instance: CastManager | null = null;

  private _initialized = false;
  private _available = false;
  private _connected = false;
  private _deviceName = '';

  /** Invoked whenever the connection state changes. */
  onStateChange: CastStateChangeHandler | null = null;

  private constructor() {}

  static getInstance(): CastManager {
    if (!CastManager._instance) {
      CastManager._instance = new CastManager();
    }
    return CastManager._instance;
  }

  /**
   * Injects the Cast sender SDK script into the page and registers the
   * `__onGCastApiAvailable` callback.  Safe to call multiple times.
   */
  initialize(): void {
    if (this._initialized) return;
    this._initialized = true;

    window.__onGCastApiAvailable = (isAvailable: boolean) => {
      this._available = isAvailable;
      if (!isAvailable) return;

      const ctx = cast.framework.CastContext.getInstance();
      ctx.setOptions({
        receiverApplicationId: CastManager.APP_ID,
        autoJoinPolicy: 'ORIGIN_SCOPED',
      });

      ctx.addEventListener(
        cast.framework.CastContextEventType.SESSION_STATE_CHANGED,
        (event) => this.handleSessionStateChange(event),
      );
      ctx.addEventListener(
        cast.framework.CastContextEventType.CAST_STATE_CHANGED,
        () => this.syncState(),
      );
    };

    const script = document.createElement('script');
    script.src =
      'https://www.gstatic.com/cv/js/sender/v1/cast_sender.js?loadCastFramework=1';
    document.head.appendChild(script);
  }

  get isAvailable(): boolean {
    return this._available;
  }

  get isConnected(): boolean {
    return this._connected;
  }

  get deviceName(): string {
    return this._deviceName;
  }

  /**
   * Opens the Cast device‑picker dialog and requests a session.
   * Throws if the SDK is not available or the user cancels.
   */
  async requestSession(): Promise<void> {
    if (!this._available) {
      throw new Error('Chromecast is not available. Use Google Chrome with a Chromecast device on the same network.');
    }
    await cast.framework.CastContext.getInstance().requestSession();
  }

  /** Ends the active cast session and stops playback on the receiver. */
  endSession(): void {
    cast.framework.CastContext.getInstance().endCurrentSession(true);
  }

  /** Serialises `message` to JSON and sends it over the custom namespace. */
  sendMessage(message: object): void {
    const session = cast.framework.CastContext.getInstance().getCurrentSession();
    if (!session) return;
    void session.sendMessage(CastManager.NAMESPACE, JSON.stringify(message));
  }

  /**
   * Registers a listener for inbound custom messages from the receiver.
   * Returns an unsubscribe function.
   */
  addMessageListener(handler: (message: object) => void): () => void {
    const session = cast.framework.CastContext.getInstance().getCurrentSession();
    if (!session) return () => {};

    const rawHandler = (_ns: string, messageStr: string) => {
      try {
        handler(JSON.parse(messageStr));
      } catch {
        // Ignore malformed messages
      }
    };

    session.addMessageListener(CastManager.NAMESPACE, rawHandler);
    return () => session.removeMessageListener(CastManager.NAMESPACE, rawHandler);
  }

  // ── Private ─────────────────────────────────────────────────────────────────

  private handleSessionStateChange(event: CastStateEvent): void {
    const { SessionState } = cast.framework;
    switch (event.sessionState) {
      case SessionState.SESSION_STARTED:
      case SessionState.SESSION_RESUMED: {
        const session = cast.framework.CastContext.getInstance().getCurrentSession();
        this._connected = true;
        this._deviceName = session?.getDeviceName() ?? '';
        this.onStateChange?.(true, this._deviceName);
        break;
      }
      case SessionState.SESSION_ENDED:
      case SessionState.SESSION_ENDING:
        this._connected = false;
        this._deviceName = '';
        this.onStateChange?.(false, '');
        break;
    }
  }

  private syncState(): void {
    const state = cast.framework.CastContext.getInstance().getCastState();
    if (state !== cast.framework.CastState.CONNECTED) {
      this._connected = false;
      this._deviceName = '';
    }
  }
}
