'use strict';

// Managed by session-worktree plugin:
// 1) SESSION_WORKTREE_NO_OPEN=1: prevent webpack-dev-server / vue-cli-service
//    (which hardcode devServer.open = true and ignore BROWSER=none) from opening browsers.
// 2) SESSION_WORKTREE_WEBPACK_FIX=1: fix Webpack 5 stalls under Windows worktree
//    node_modules junction/hardlink + resolve.symlinks=false by patching snapshot.managedPaths,
//    watchOptions.ignored, and isolating loader / filesystem / plugin caches per worktree.

const path = require('node:path');
const fs = require('node:fs');

const enableNoOpen = process.env.SESSION_WORKTREE_NO_OPEN === '1';
const enableWebpackFix = process.env.SESSION_WORKTREE_WEBPACK_FIX === '1';

if (enableNoOpen || enableWebpackFix) {
  const Module = require('node:module');
  const origLoad = Module._load;

  const noopOpen = () => Promise.resolve();
  noopOpen.openApp = () => Promise.resolve();
  noopOpen.apps = {};

  const worktreeRoot = process.env.SESSION_WORKTREE_PATH || process.cwd();
  const isolatedCacheBase = path.join(worktreeRoot, '.ai-tmp', 'webpack-cache');
  const managedNodeModulesRe = /^(.+?[\\/]node_modules[\\/])/;
  const nodeModulesCacheRe = /node_modules[\\/]\.cache(?:[\\/](.*))?$/i;
  const wrappedWebpackCache = new WeakMap();

  function rewriteCachePath(val, fallbackSubdir) {
    if (val === true) {
      return path.join(isolatedCacheBase, fallbackSubdir);
    }
    if (typeof val === 'string') {
      const m = val.match(nodeModulesCacheRe);
      if (m) {
        return m[1] ? path.join(isolatedCacheBase, m[1]) : path.join(isolatedCacheBase, fallbackSubdir);
      }
    }
    return val;
  }

  function patchLoaderEntry(entry) {
    if (!entry || typeof entry !== 'object') return;
    const loaderStr = typeof entry.loader === 'string' ? entry.loader : '';
    const isCacheableLoader = /(?:babel-loader|cache-loader|eslint-loader|ts-loader|thread-loader|vue-loader)/i.test(loaderStr);
    const opts = entry.options;
    if (opts && typeof opts === 'object') {
      if ('cacheDirectory' in opts) {
        const sub = /babel/i.test(loaderStr)
          ? 'babel-loader'
          : (/cache-loader/i.test(loaderStr) ? 'cache-loader' : 'loader-cache');
        opts.cacheDirectory = rewriteCachePath(opts.cacheDirectory, sub);
      } else if (isCacheableLoader && /cache-loader/i.test(loaderStr) && !opts.cacheDirectory) {
        opts.cacheDirectory = path.join(isolatedCacheBase, 'cache-loader');
      }
      if ('cacheLocation' in opts) {
        opts.cacheLocation = rewriteCachePath(opts.cacheLocation, 'eslint-cache');
      }
    }
  }

  function patchRules(rules) {
    if (!Array.isArray(rules)) return;
    for (const rule of rules) {
      if (!rule || typeof rule !== 'object') continue;
      patchLoaderEntry(rule);
      if (Array.isArray(rule.use)) {
        for (const u of rule.use) patchLoaderEntry(u);
      } else if (rule.use && typeof rule.use === 'object') {
        patchLoaderEntry(rule.use);
      }
      if (Array.isArray(rule.loaders)) {
        for (const u of rule.loaders) patchLoaderEntry(u);
      }
      if (Array.isArray(rule.oneOf)) patchRules(rule.oneOf);
      if (Array.isArray(rule.rules)) patchRules(rule.rules);
    }
  }

  function patchWatchIgnored(existing) {
    const extras = ['**/node_modules/**', '**/.worktrees/**', '**/.git/**'];
    if (!existing) return extras;
    if (typeof existing === 'string') {
      const list = [existing];
      for (const g of extras) {
        if (!list.includes(g)) list.push(g);
      }
      return list;
    }
    if (Array.isArray(existing)) {
      const list = existing.slice();
      for (const g of extras) {
        if (!list.includes(g)) list.push(g);
      }
      return list;
    }
    if (existing instanceof RegExp) {
      const src = existing.source || '';
      if (src.includes('.worktrees') && src.includes('.git')) return existing;
      try {
        return new RegExp(`(?:${src})|(?:[\\\\/](?:\\.git|\\.worktrees)[\\\\/])`, existing.flags);
      } catch {
        return existing;
      }
    }
    return existing;
  }

  function patchPluginList(list) {
    if (!Array.isArray(list)) return;
    for (const p of list) {
      if (!p || typeof p !== 'object') continue;
      if (p.options && typeof p.options === 'object') {
        if (typeof p.options.cache === 'string') {
          p.options.cache = rewriteCachePath(p.options.cache, 'plugin-cache');
        }
        if (typeof p.options.cacheLocation === 'string') {
          p.options.cacheLocation = rewriteCachePath(p.options.cacheLocation, 'plugin-cache');
        }
        if (typeof p.options.cacheDirectory === 'string') {
          p.options.cacheDirectory = rewriteCachePath(p.options.cacheDirectory, 'plugin-cache');
        }
      }
    }
  }

  function patchWebpackConfig(cfg) {
    if (!cfg) return cfg;
    if (Array.isArray(cfg)) {
      return cfg.map((c) => patchWebpackConfig(c));
    }
    if (typeof cfg === 'function') {
      return function patchedConfigFn(...args) {
        const res = cfg.apply(this, args);
        if (res && typeof res.then === 'function') {
          return res.then((resolved) => patchWebpackConfig(resolved));
        }
        return patchWebpackConfig(res);
      };
    }
    if (typeof cfg !== 'object') return cfg;

    try {
      try {
        fs.mkdirSync(isolatedCacheBase, { recursive: true });
      } catch {
        // ignore
      }

      // 1) Fix Webpack 5 snapshot.managedPaths mismatch under junction/symlink + resolve.symlinks: false
      cfg.snapshot = cfg.snapshot && typeof cfg.snapshot === 'object' ? { ...cfg.snapshot } : {};
      const curManaged = Array.isArray(cfg.snapshot.managedPaths) ? [...cfg.snapshot.managedPaths] : [];
      const hasRegex = curManaged.some(
        (p) => p instanceof RegExp && p.source === managedNodeModulesRe.source
      );
      if (!hasRegex) {
        curManaged.unshift(managedNodeModulesRe);
      }
      cfg.snapshot.managedPaths = curManaged;

      // 2) Prevent watchpack from scanning nested .worktrees or git internals
      cfg.watchOptions = cfg.watchOptions && typeof cfg.watchOptions === 'object' ? { ...cfg.watchOptions } : {};
      cfg.watchOptions.ignored = patchWatchIgnored(cfg.watchOptions.ignored);

      // 3) Isolate loader caches (babel-loader, cache-loader, eslint-loader, etc.) out of node_modules/.cache
      if (cfg.module && Array.isArray(cfg.module.rules)) {
        patchRules(cfg.module.rules);
      }

      // 4) Isolate Webpack 5 filesystem cache
      if (cfg.cache && typeof cfg.cache === 'object' && cfg.cache.type === 'filesystem') {
        if (!cfg.cache.cacheDirectory) {
          cfg.cache.cacheDirectory = path.join(isolatedCacheBase, 'webpack');
        } else {
          cfg.cache.cacheDirectory = rewriteCachePath(cfg.cache.cacheDirectory, 'webpack');
        }
      }

      // 5) Isolate plugin / minimizer caches pointing to node_modules/.cache
      patchPluginList(cfg.plugins);
      if (cfg.optimization && Array.isArray(cfg.optimization.minimizer)) {
        patchPluginList(cfg.optimization.minimizer);
      }
    } catch {
      // ignore
    }
    return cfg;
  }

  function wrapWebpack(webpackFn) {
    if (typeof webpackFn !== 'function') return webpackFn;
    if (wrappedWebpackCache.has(webpackFn)) return wrappedWebpackCache.get(webpackFn);
    const proxy = new Proxy(webpackFn, {
      apply(target, thisArg, argList) {
        if (argList && argList.length > 0 && argList[0]) {
          const nextArgs = argList.slice();
          nextArgs[0] = patchWebpackConfig(nextArgs[0]);
          return Reflect.apply(target, thisArg, nextArgs);
        }
        return Reflect.apply(target, thisArg, argList);
      },
    });
    wrappedWebpackCache.set(webpackFn, proxy);
    return proxy;
  }

  Module._load = function patchedLoad(request, parent, isMain) {
    if (enableNoOpen && request === 'open') {
      const parentId = parent && parent.filename ? String(parent.filename) : '';
      if (
        !parentId ||
        parentId.includes('webpack-dev-server') ||
        parentId.includes('cli-service') ||
        parentId.includes('vite')
      ) {
        return noopOpen;
      }
    }

    const loaded = origLoad.apply(this, arguments);

    if (enableWebpackFix && request === 'webpack' && typeof loaded === 'function') {
      return wrapWebpack(loaded);
    }

    return loaded;
  };
}
