'use strict';
// User-facing text of the worker in the plugin's two languages. The logic page passes Cindy's
// interface language with every request; it is kept for the request's whole async chain, so
// errors, progress messages and install log lines come out in that language. Simplified
// Chinese (zh-CN) gets Chinese; every other language gets English, as Cindy asks of plugins
// that ship no translation for it.

const { AsyncLocalStorage } = require('node:async_hooks');

const store = new AsyncLocalStorage();

const en = require('./i18n/en.cjs');
const zh = require('./i18n/zh.cjs');

const CATALOGS = { en, zh };

/** 'zh' for Simplified Chinese, 'en' for everything else. Accepts Cindy locales or 'zh' / 'en'. */
function langOf(locale) {
  const value = String(locale || '').toLowerCase();
  return value === 'zh' || value === 'zh-cn' ? 'zh' : 'en';
}

/** Run `fn` with `locale` as the language of every message it produces, async work included. */
function withLocale(locale, fn) {
  return store.run({ lang: langOf(locale) }, fn);
}

function lang() {
  const current = store.getStore();
  return current ? current.lang : 'en';
}

function t(key, ...args) {
  const entry = CATALOGS[lang()][key] ?? en[key];
  if (entry === undefined) return key;
  return typeof entry === 'function' ? entry(...args) : entry;
}

module.exports = { t, withLocale, langOf, lang, CATALOGS };
