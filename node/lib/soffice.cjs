'use strict';
// Runs LibreOffice headless with plugin-owned profiles, one conversion at a time.
// The profiles never touch the user's own LibreOffice settings, disable macros, and on
// macOS point fontconfig at the system fonts so Chinese, Japanese and Korean text renders.

const fs = require('node:fs');
const fsp = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { run, OfficeError, makeTempDir, removeQuietly, isFile } = require('./util.cjs');
const { pluginDirs, officeFontDirs, installHints } = require('./engines.cjs');

const COMMON_SETTINGS = [
  ['/org.openoffice.Office.Common/Security/Scripting', 'MacroSecurityLevel', '3'],
  ['/org.openoffice.Office.Common/Security/Scripting', 'DisableMacrosExecution', 'true'],
  ['/org.openoffice.Office.Recovery/AutoSave', 'Enabled', 'false'],
  ['/org.openoffice.Office.Common/Misc', 'UseOpenCL', 'false'],
];
const RECALC_SETTINGS = [
  // 0 = always recalculate when loading, for Excel 2007+ and OpenDocument workbooks.
  ['/org.openoffice.Office.Calc/Formula/Load', 'OOXMLRecalcMode', '0'],
  ['/org.openoffice.Office.Calc/Formula/Load', 'ODFRecalcMode', '0'],
];

function registryXml(settings) {
  const items = settings.map(([p, name, value]) =>
    `<item oor:path="${p}"><prop oor:name="${name}" oor:op="fuse"><value>${value}</value></prop></item>`);
  return '<?xml version="1.0" encoding="UTF-8"?>\n'
    + '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
    + items.join('\n') + '\n</oor:items>\n';
}

/** Create the profile on first use; later runs keep LibreOffice's own additions. */
async function ensureProfile(kind) {
  const dir = path.join(pluginDirs().cache, `profile-${kind}`);
  const registry = path.join(dir, 'user', 'registrymodifications.xcu');
  if (!isFile(registry)) {
    await fsp.mkdir(path.dirname(registry), { recursive: true });
    const settings = kind === 'recalc' ? [...COMMON_SETTINGS, ...RECALC_SETTINGS] : COMMON_SETTINGS;
    await fsp.writeFile(registry, registryXml(settings));
  }
  return dir;
}

// Windows CJK fonts mapped to the macOS fonts with the same role.
const MAC_ALIASES = [
  [['Microsoft YaHei', '微软雅黑', 'Microsoft YaHei UI', 'DengXian', '等线', 'SimHei', '黑体'], ['PingFang SC', 'Hiragino Sans GB', 'Heiti SC', 'STHeiti']],
  [['SimSun', '宋体', 'NSimSun', '新宋体', 'SimSun-ExtB', 'STSong', '华文宋体'], ['Songti SC', 'STSong', 'PingFang SC']],
  [['KaiTi', '楷体', 'KaiTi_GB2312', '楷体_GB2312', 'STKaiti', '华文楷体'], ['Kaiti SC', 'STKaiti', 'Songti SC']],
  [['FangSong', '仿宋', 'FangSong_GB2312', '仿宋_GB2312', 'STFangsong', '华文仿宋'], ['STFangsong', 'Songti SC']],
  [['Microsoft JhengHei', '微軟正黑體', 'PMingLiU', 'MingLiU', '新細明體', '細明體'], ['PingFang TC', 'Heiti TC', 'Songti TC']],
  [['MS Gothic', 'ＭＳ ゴシック', 'MS PGothic', 'ＭＳ Ｐゴシック', 'Meiryo', 'メイリオ', 'Yu Gothic', '游ゴシック', 'Yu Gothic UI'], ['Hiragino Sans', 'Hiragino Kaku Gothic ProN']],
  [['MS Mincho', 'ＭＳ 明朝', 'MS PMincho', 'ＭＳ Ｐ明朝', 'Yu Mincho', '游明朝'], ['Hiragino Mincho ProN', 'Hiragino Mincho Pro']],
  [['Malgun Gothic', '맑은 고딕', 'Gulim', '굴림', 'Dotum', '돋움'], ['Apple SD Gothic Neo', 'AppleGothic']],
  [['Batang', '바탕', 'Gungsuh', '궁서'], ['AppleMyungjo', 'Apple SD Gothic Neo']],
  [['sans-serif'], ['PingFang SC', 'Hiragino Sans', 'Apple SD Gothic Neo']],
  [['serif'], ['Songti SC', 'Hiragino Mincho ProN', 'AppleMyungjo']],
];

function escapeXml(text) {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/** macOS only: headless LibreOffice uses its bundled fontconfig, which by default finds no system CJK font. */
async function fontconfigEnv() {
  if (process.platform !== 'darwin') return {};
  const root = path.join(pluginDirs().cache, 'fontconfig');
  const home = require('node:os').homedir();
  const dirs = ['/System/Library/Fonts', '/Library/Fonts', path.join(home, 'Library', 'Fonts'),
    '/System/Library/AssetsV2', '/System/Library/Assets', ...officeFontDirs()];
  const aliases = MAC_ALIASES.map(([families, prefer]) => families.map((family) =>
    `  <alias binding="same"><family>${escapeXml(family)}</family><prefer>${prefer.map((p) => `<family>${escapeXml(p)}</family>`).join('')}</prefer></alias>`).join('\n'));
  const xml = '<?xml version="1.0"?>\n<!DOCTYPE fontconfig SYSTEM "fonts.dtd">\n<fontconfig>\n'
    + dirs.map((d) => `  <dir>${escapeXml(d)}</dir>`).join('\n') + '\n'
    + `  <cachedir>${escapeXml(path.join(root, 'cache'))}</cachedir>\n`
    + aliases.join('\n') + '\n</fontconfig>\n';
  const file = path.join(root, 'fonts.conf');
  let current = null;
  try { current = await fsp.readFile(file, 'utf8'); } catch { /* first run */ }
  if (current !== xml) {
    await fsp.mkdir(path.join(root, 'cache'), { recursive: true });
    await fsp.writeFile(file, xml);
  }
  return { FONTCONFIG_FILE: file };
}

let queue = Promise.resolve();

/** Serialize LibreOffice runs: each profile supports one instance and conversions are CPU-heavy. */
function exclusive(task) {
  const next = queue.then(task, task);
  queue = next.catch(() => {});
  return next;
}

/**
 * Convert `input` with `filter` into a fresh directory and return the produced file paths.
 * The input is copied into a private folder first, so nothing is written next to the user's file.
 */
function convert(engines, { input, filter, profile = 'default', timeoutMs = 180000, onTick }) {
  if (!engines.soffice) {
    throw new OfficeError('ENGINE_UNAVAILABLE', 'LibreOffice is not installed on this computer, so Office files cannot be rendered or converted.',
      installHints().libreoffice);
  }
  return exclusive(async () => {
    const work = await makeTempDir(path.join(pluginDirs().temp, 'work'), 'run-');
    try {
      const inDir = path.join(work, 'in');
      const outDir = path.join(work, 'out');
      await fsp.mkdir(inDir);
      await fsp.mkdir(outDir);
      // ASCII stem keeps LibreOffice's output naming predictable; the extension decides the import filter.
      const source = path.join(inDir, `document${path.extname(input).toLowerCase()}`);
      await fsp.copyFile(input, source);
      const profileDir = await ensureProfile(profile);
      await removeQuietly(path.join(profileDir, '.lock'));
      const env = { ...process.env, ...(await fontconfigEnv()), SAL_DISABLE_PRINTERLIST: '1', SAL_DISABLE_DEFAULTPRINTER: '1' };
      const args = [
        `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
        '--headless', '--invisible', '--nologo', '--nodefault', '--norestore', '--nolockcheck',
        '--convert-to', filter, '--outdir', outDir, source,
      ];
      const result = await run(engines.soffice.path, args, { env, cwd: work, timeoutMs, onTick });
      if (result.timedOut) {
        throw new OfficeError('ENGINE_TIMEOUT', `LibreOffice did not finish within ${Math.round(timeoutMs / 1000)} seconds.`,
          'Very large or damaged files can take too long; try fewer pages, or open and re-save the file in Office first.');
      }
      const produced = fs.readdirSync(outDir).map((name) => path.join(outDir, name)).filter(isFile);
      if (!produced.length) {
        const detail = (result.stderr || result.stdout || '').split('\n').filter((l) => l && !/fontconfig/i.test(l)).slice(-3).join(' ').slice(0, 400);
        throw new OfficeError('CONVERSION_FAILED', `LibreOffice could not convert this file${detail ? `: ${detail}` : '.'}`,
          'Check that the file opens in an Office application and is not password-protected or damaged.');
      }
      return { work, files: produced };
    } catch (error) {
      await removeQuietly(work);
      throw error;
    }
  });
}

module.exports = { convert };
