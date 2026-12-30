// 多主题智能配色重映射：
// - 中性色（黑、白、灰）按当前主题的纸面底色与墨色线性插值，兼顾浅色护眼纸与深色夜读主题
// - 彩色在深色主题下反转亮度并保留色相与饱和度（红字仍是红色），并提亮过暗的彩色文字
// - 彩色在浅色主题下保留原色相，适度收束高亮底纹使其与纸张亮度协调

export type Rgba = [number, number, number, number];

export interface ColorPalette {
  paper: [number, number, number];
  ink: [number, number, number];
  paperL: number;
  inkL: number;
  isDark: boolean;
}

const paletteCache = new Map<string, ColorPalette>();

/** 解析 #rrggbb / rgb() / rgba()（浏览器规范化后的写法） */
export function parseColor(s: string): Rgba | null {
  const hex = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(s);
  if (hex) return [parseInt(hex[1], 16), parseInt(hex[2], 16), parseInt(hex[3], 16), 1];
  const m = /^rgba?\(([\d.]+),\s*([\d.]+),\s*([\d.]+)(?:,\s*([\d.]+))?\)$/.exec(s);
  return m ? [Number(m[1]), Number(m[2]), Number(m[3]), m[4] === undefined ? 1 : Number(m[4])] : null;
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (!s) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const f = (t: number) => {
    t = (t + 1) % 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
}

export function createPalette(bgHex: string, textHex: string, isDark: boolean): ColorPalette {
  const key = `${bgHex}|${textHex}|${isDark ? 1 : 0}`;
  const hit = paletteCache.get(key);
  if (hit) return hit;
  const bg = parseColor(bgHex) ?? (isDark ? [28, 28, 30, 1] : [251, 250, 248, 1]);
  const fg = parseColor(textHex) ?? (isDark ? [208, 206, 200, 1] : [38, 38, 40, 1]);
  const paper: [number, number, number] = [bg[0], bg[1], bg[2]];
  const ink: [number, number, number] = [fg[0], fg[1], fg[2]];
  const paperL = rgbToHsl(paper[0] / 255, paper[1] / 255, paper[2] / 255)[2];
  const inkL = rgbToHsl(ink[0] / 255, ink[1] / 255, ink[2] / 255)[2];
  const p: ColorPalette = { paper, ink, paperL, inkL, isDark };
  paletteCache.set(key, p);
  return p;
}

function fmt(r: number, g: number, b: number, a: number): string {
  return a === 1 ? `rgb(${r},${g},${b})` : `rgba(${r},${g},${b},${a})`;
}

/**
 * 按当前主题调色板重映射颜色，写法为 rgb(r,g,b) 或 rgba(r,g,b,a)。
 * role 为 'text' 时在深色主题下额外提亮彩色文字（深红、深蓝直接反转后在深色背景上偏暗）。
 */
export function themeColor([r0, g0, b0, a]: Rgba, palette: ColorPalette, role: 'text' | 'fill' = 'fill'): string {
  const [h, s, l] = rgbToHsl(r0 / 255, g0 / 255, b0 / 255);
  // 中性灰/白/黑：直接沿主题纸面到墨色插值，保留各主题的纸墨色调
  if (s <= 0.08) {
    const t = 1 - l;
    const r = Math.round(palette.paper[0] + (palette.ink[0] - palette.paper[0]) * t);
    const g = Math.round(palette.paper[1] + (palette.ink[1] - palette.paper[1]) * t);
    const b = Math.round(palette.paper[2] + (palette.ink[2] - palette.paper[2]) * t);
    return fmt(r, g, b, a);
  }
  let l2: number;
  if (palette.isDark) {
    l2 = palette.paperL + (1 - l) * (palette.inkL - palette.paperL);
    if (role === 'text' && s > 0.15) {
      l2 = Math.max(l2, Math.max(0.62, palette.paperL + 0.44));
    }
  } else {
    l2 = role === 'fill' ? l * palette.paperL : Math.min(l, palette.paperL);
  }
  const [r, g, b] = hslToRgb(h, s, l2).map((v) => Math.round(v * 255));
  return fmt(r, g, b, a);
}
