/**
 * OdinSheet Agent (OSA) - Lightweight Offline-First App Shell Service Worker
 *
 * Strategy:
 * 1. Core App Shell (./, app/*.css, app/*.js): Instant Cache-First startup +
 *    atomic post-load background revalidation (zero version skew across modules).
 * 2. On-demand Vendor Engines (vendor/*.js): Cached on first use for instant subsequent loads.
 * 3. Strict Isolation: Only intercepts same-origin GET requests for OSA's app shell and
 *    vendor JS/CSS assets. Never touches LLM API calls, local Ollama/LM Studio endpoints,
 *    CORS proxies, /cdn-cgi/* analytics, /sw.js, or non-app static files.
 *
 * (C) OdinCode - OdinSheet Agent (OSA)
 */
(function () {
    'use strict';

    const CACHE_PREFIX = 'osa-app-shell-';
    const CACHE_NAME = `${CACHE_PREFIX}v1`;
    const REFRESH_COOLDOWN_MS = 15000;

    const APP_SHELL_RELATIVE = [
        './',
        './app/odinsheet.css',
        './app/app.css',
        './app/osa-core.js',
        './app/odinsheet.js',
        './app/osa-state.js',
        './app/osa-adapter.js',
        './app/osa-agent-apis.js',
        './app/osa-charts.js',
        './app/osa-prompts.js',
        './app/osa-runtime.js',
        './app/osa-ui.js'
    ];

    let _lastRefreshAt = 0;
    let _refreshInFlight = null;

    function getScopeHref() {
        if (self.registration && self.registration.scope) {
            return self.registration.scope;
        }
        return new URL('./', self.location.href).href;
    }

    function getRootUrl() {
        return new URL('./', getScopeHref()).href;
    }

    function getAppShellUrls() {
        const scopeHref = getScopeHref();
        return APP_SHELL_RELATIVE.map((rel) => new URL(rel, scopeHref).href);
    }

    function isCacheableResponse(response) {
        return Boolean(response && response.status === 200 && response.type === 'basic');
    }

    async function toCleanResponse(response) {
        if (!response || !response.redirected) return response;
        const body = await response.arrayBuffer();
        const headers = new Headers(response.headers);
        return new Response(body, {
            status: response.status,
            statusText: response.statusText,
            headers
        });
    }

    async function fetchAndStoreAtomically(urls, fetchOptions) {
        const results = await Promise.all(
            urls.map(async (url) => {
                const res = await fetch(url, fetchOptions);
                if (!isCacheableResponse(res)) {
                    throw new Error(`Uncacheable response for ${url}: ${res ? res.status : 'null'}`);
                }
                const clean = await toCleanResponse(res);
                return [url, clean];
            })
        );
        const cache = await caches.open(CACHE_NAME);
        await Promise.all(results.map(([url, res]) => cache.put(url, res)));
        return true;
    }

    async function precacheAppShell() {
        try {
            await fetchAndStoreAtomically(getAppShellUrls(), undefined);
        } catch (_) {
            // Best-effort precache; runtime fetch fallback handles any uncached asset.
        }
    }

    async function refreshAppShell(force) {
        const now = Date.now();
        if (!force && now - _lastRefreshAt < REFRESH_COOLDOWN_MS) {
            return false;
        }
        if (_refreshInFlight) {
            return _refreshInFlight;
        }
        _refreshInFlight = (async () => {
            try {
                await fetchAndStoreAtomically(getAppShellUrls(), { cache: 'no-cache' });
                _lastRefreshAt = Date.now();
                return true;
            } catch (_) {
                // Keep existing intact cache untouched when offline or partial failure occurs.
                return false;
            } finally {
                _refreshInFlight = null;
            }
        })();
        return _refreshInFlight;
    }

    async function cacheFirstOrFetch(cacheKey, request) {
        try {
            const cache = await caches.open(CACHE_NAME);
            const cached = await cache.match(cacheKey);
            if (cached) return cached;

            const networkRes = await fetch(request);
            if (isCacheableResponse(networkRes)) {
                const clean = await toCleanResponse(networkRes.clone());
                cache.put(cacheKey, clean).catch(() => {});
                return networkRes.redirected ? toCleanResponse(networkRes) : networkRes;
            }
            return networkRes;
        } catch (_) {
            return fetch(request);
        }
    }

    async function revalidateAssetInBackground(cacheKey, fetchOptions) {
        try {
            const networkRes = await fetch(cacheKey, fetchOptions);
            if (!isCacheableResponse(networkRes)) return;
            const clean = await toCleanResponse(networkRes);
            const cache = await caches.open(CACHE_NAME);
            await cache.put(cacheKey, clean);
        } catch (_) {
            // Silent background failure when offline.
        }
    }

    self.addEventListener('install', (event) => {
        self.skipWaiting();
        event.waitUntil(precacheAppShell());
    });

    self.addEventListener('activate', (event) => {
        event.waitUntil((async () => {
            try {
                const keys = await caches.keys();
                await Promise.all(
                    keys
                        .filter((key) => key.startsWith(CACHE_PREFIX) && key !== CACHE_NAME)
                        .map((key) => caches.delete(key))
                );
            } catch (_) {}
            if (self.clients && typeof self.clients.claim === 'function') {
                await self.clients.claim();
            }
        })());
    });

    self.addEventListener('message', (event) => {
        const data = event && event.data;
        if (!data || typeof data !== 'object') return;
        if (data.type === 'OSA_REFRESH_SHELL') {
            event.waitUntil(refreshAppShell(Boolean(data.force)));
        }
    });

    self.addEventListener('fetch', (event) => {
        const request = event.request;
        if (!request || request.method !== 'GET') return;

        let url;
        try {
            url = new URL(request.url);
        } catch (_) {
            return;
        }

        // Strict origin boundary: never intercept external LLM APIs, localhost models, or CDNs.
        if (url.origin !== self.location.origin) return;

        const scopeUrl = new URL(getScopeHref());
        const scopePath = scopeUrl.pathname;
        if (!url.pathname.startsWith(scopePath)) return;

        const relPath = url.pathname.slice(scopePath.length);

        // Never intercept SW script itself or Cloudflare /cdn-cgi/* endpoints (e.g. Web Analytics).
        if (relPath === 'sw.js' || relPath.startsWith('cdn-cgi/')) return;

        // 1. App root navigation (/, /index.html, with or without query string)
        if (request.mode === 'navigate' && (relPath === '' || relPath === 'index.html')) {
            const rootUrl = getRootUrl();
            event.respondWith(cacheFirstOrFetch(rootUrl, new Request(rootUrl, { credentials: 'same-origin' })));
            return;
        }

        const appShellUrls = getAppShellUrls();
        // 2. Core precached app shell assets (served from same generation; refreshed atomically post-load)
        if (appShellUrls.includes(url.href)) {
            event.respondWith(cacheFirstOrFetch(url.href, request));
            return;
        }

        // 3. On-demand vendor libraries & optional app/*.js|css modules
        const isStaticAsset = /\.(?:js|css)$/i.test(relPath);
        if (isStaticAsset && (relPath.startsWith('vendor/') || relPath.startsWith('app/'))) {
            event.respondWith((async () => {
                try {
                    const cache = await caches.open(CACHE_NAME);
                    const cached = await cache.match(url.href);
                    if (cached) {
                        if (relPath.startsWith('app/')) {
                            event.waitUntil(revalidateAssetInBackground(url.href, { cache: 'no-cache' }));
                        }
                        return cached;
                    }
                    const networkRes = await fetch(request);
                    if (isCacheableResponse(networkRes)) {
                        const clean = await toCleanResponse(networkRes.clone());
                        cache.put(url.href, clean).catch(() => {});
                    }
                    return networkRes;
                } catch (_) {
                    return fetch(request);
                }
            })());
        }
    });
})();
