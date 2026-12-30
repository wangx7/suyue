// 主题单一真相源（参考 mp-look 七大经典阅读主题）
// 日间浅色（4 款）：雪瓷白 · 米黄纸 · 森野浅绿 · 抹茶绿
// 暗夜深色（3 款）：静夜炭 · 森野深林 · 暖咖暗夜
// 支持「跟随系统 / 跟随 VS Code」，并分别记忆浅色与深色偏好主题。

export type ThemeId =
  | 'white'
  | 'paper'
  | 'everforest-light'
  | 'green'
  | 'black'
  | 'everforest-dark'
  | 'gruvbox-dark';

export interface ThemeMeta {
  id: ThemeId;
  /** 简短名称（卡片展示） */
  name: string;
  /** 完整名称 */
  fullName: string;
  desc: string;
  isDark: boolean;
  /** 画布底色（兼作预览与 Word 重映射基准） */
  bg: string;
  /** 正文字色（兼作预览与 Word 重映射基准） */
  text: string;
  /** 点缀色 */
  accent: string;
  /** 点缀色上的前景色（如勾选对钩） */
  accentFg: string;
}

export const THEMES: Record<ThemeId, ThemeMeta> = {
  white: {
    id: 'white',
    name: '雪瓷白',
    fullName: '雪瓷白',
    desc: '美术馆冷白纸 · Flexoki 墨蓝',
    isDark: false,
    bg: '#FBFAF8',
    text: '#262628',
    accent: '#205EA6',
    accentFg: '#FFFFFF',
  },
  paper: {
    id: 'paper',
    name: '米黄纸',
    fullName: '米黄纸',
    desc: '经典米黄轻型纸 · 温润长读',
    isDark: false,
    bg: '#F5EFD9',
    text: '#3F3428',
    accent: '#9A4E1E',
    accentFg: '#FAF6E7',
  },
  'everforest-light': {
    id: 'everforest-light',
    name: '森野绿',
    fullName: '森野浅绿',
    desc: 'Everforest 苔藓软绿 · 森林护眼',
    isDark: false,
    bg: '#E8E5D5',
    text: '#414E55',
    accent: '#2B6D4E',
    accentFg: '#F7F5EA',
  },
  green: {
    id: 'green',
    name: '抹茶绿',
    fullName: '抹茶绿',
    desc: 'Matcha 现代抹茶纸 · 久读不倦',
    isDark: false,
    bg: '#DDE4D0',
    text: '#2C352D',
    accent: '#32613D',
    accentFg: '#F1F5EB',
  },
  black: {
    id: 'black',
    name: '静夜炭',
    fullName: '静夜炭',
    desc: 'Apple Quiet 柔炭黑 · 抗散光夜读',
    isDark: true,
    bg: '#1C1C1E',
    text: '#D0CEC8',
    accent: '#E0A364',
    accentFg: '#1C1C1E',
  },
  'everforest-dark': {
    id: 'everforest-dark',
    name: '森野夜',
    fullName: '森野深林',
    desc: 'Everforest 深林石板 · 零疲劳夜读',
    isDark: true,
    bg: '#272E33',
    text: '#D3C6AA',
    accent: '#A7C080',
    accentFg: '#1E2326',
  },
  'gruvbox-dark': {
    id: 'gruvbox-dark',
    name: '暖咖夜',
    fullName: '暖咖暗夜',
    desc: 'Gruvbox 复古暖褐 · 极低蓝光',
    isDark: true,
    bg: '#282828',
    text: '#EBDBB2',
    accent: '#FE8019',
    accentFg: '#1D2021',
  },
};

export const THEME_ORDER: ThemeId[] = [
  'white',
  'paper',
  'everforest-light',
  'green',
  'black',
  'everforest-dark',
  'gruvbox-dark',
];

export const LIGHT_THEMES: ThemeMeta[] = THEME_ORDER.map((id) => THEMES[id]).filter((t) => !t.isDark);
export const DARK_THEMES: ThemeMeta[] = THEME_ORDER.map((id) => THEMES[id]).filter((t) => t.isDark);

const KEY = 'anyue.theme';
const FOLLOW_KEY = 'anyue.theme.follow';
const LIGHT_KEY = 'anyue.theme.light';
const DARK_KEY = 'anyue.theme.dark';

const media = matchMedia('(prefers-color-scheme: dark)');
const themeListeners = new Set<(dark: boolean) => void>();
const uiListeners = new Set<() => void>();

let currentId: ThemeId = 'white';
let followSystem = true;
let lightPref: ThemeId = 'white';
let darkPref: ThemeId = 'black';
let appliedId: ThemeId | '' = '';
/** 宿主（VS Code）给出的深浅色，有值时“跟随系统”改为跟随它 */
let hostDark: boolean | null = null;
let followLabel = '跟随系统';

function isThemeId(raw: string | null): raw is ThemeId {
  return !!raw && raw in THEMES;
}

function systemIsDark(): boolean {
  return hostDark ?? media.matches;
}

function save(key: string, value: string) {
  try {
    localStorage.setItem(key, value);
  } catch {
    /* 存储不可用时忽略 */
  }
}

function read(key: string): string | null {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}

export function getFollowSystemLabel(): string {
  return followLabel;
}

export function setFollowSystemLabel(label: string) {
  followLabel = label;
}

export function getTheme(): ThemeMeta {
  return THEMES[currentId];
}

export function getThemeId(): ThemeId {
  return currentId;
}

export function isFollowSystem(): boolean {
  return followSystem;
}

export function isDark(): boolean {
  return THEMES[currentId].isDark;
}

/** 渲染器订阅：仅在实际生效的主题变化时触发 */
export function onThemeChange(fn: (dark: boolean) => void): () => void {
  themeListeners.add(fn);
  return () => themeListeners.delete(fn);
}

/** 界面控件订阅：主题或跟随系统状态变化时均触发 */
export function onThemeUiChange(fn: () => void): () => void {
  uiListeners.add(fn);
  return () => uiListeners.delete(fn);
}

function apply() {
  const theme = THEMES[currentId];
  const root = document.documentElement;
  root.dataset.scheme = theme.isDark ? 'dark' : 'light';
  const changed = appliedId !== theme.id || root.dataset.theme !== theme.id;
  if (changed) {
    appliedId = theme.id;
    root.dataset.theme = theme.id;
    themeListeners.forEach((fn) => fn(theme.isDark));
  }
  uiListeners.forEach((fn) => fn());
}

export function setHostDark(dark: boolean) {
  hostDark = dark;
  if (followSystem) {
    currentId = dark ? darkPref : lightPref;
    apply();
  }
}

export function setTheme(id: ThemeId) {
  const theme = THEMES[id];
  if (!theme) return;
  currentId = id;
  save(KEY, id);

  if (theme.isDark) {
    darkPref = id;
    save(DARK_KEY, id);
  } else {
    lightPref = id;
    save(LIGHT_KEY, id);
  }

  // 若用户手动选择了与当前系统深浅相反的主题，自动关闭「跟随系统」避免被系统状态覆写
  if (followSystem && theme.isDark !== systemIsDark()) {
    followSystem = false;
    save(FOLLOW_KEY, '0');
  }
  apply();
}

export function setFollowSystem(enabled: boolean) {
  followSystem = enabled;
  save(FOLLOW_KEY, enabled ? '1' : '0');
  if (enabled) {
    currentId = systemIsDark() ? darkPref : lightPref;
    save(KEY, currentId);
  }
  apply();
}

export function cycleTheme(): ThemeId {
  const next = THEME_ORDER[(THEME_ORDER.indexOf(currentId) + 1) % THEME_ORDER.length];
  setTheme(next);
  return next;
}

export function initTheme() {
  const savedLight = read(LIGHT_KEY);
  if (isThemeId(savedLight) && !THEMES[savedLight].isDark) lightPref = savedLight;

  const savedDark = read(DARK_KEY);
  if (isThemeId(savedDark) && THEMES[savedDark].isDark) darkPref = savedDark;

  followSystem = read(FOLLOW_KEY) !== '0';

  if (followSystem) {
    currentId = systemIsDark() ? darkPref : lightPref;
  } else {
    const savedTheme = read(KEY);
    currentId = isThemeId(savedTheme) ? savedTheme : systemIsDark() ? darkPref : lightPref;
  }

  apply();
  media.addEventListener('change', () => {
    if (!followSystem) return;
    currentId = systemIsDark() ? darkPref : lightPref;
    apply();
  });
}
