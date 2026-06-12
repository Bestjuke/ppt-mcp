import type {
  BackgroundInput,
  DecorationInput,
  SlideInput,
  TextStyle,
  ThemeConfig,
} from "./types.js";

/** 內建主題預設（對應 ppt-designer color-palettes） */
export const THEME_PRESETS: Record<string, ThemeConfig> = {
  graphite: {
    name: "graphite",
    primary: "37474F",
    secondary: "78909C",
    accent: "00E5FF",
    background: "FAFAFA",
    titleColor: "263238",
    bodyColor: "455A64",
    subtitleColor: "78909C",
    fontFace: "Microsoft JhengHei",
    titleFontFace: "Microsoft JhengHei",
  },
  electric: {
    name: "electric",
    primary: "6C63FF",
    secondary: "3ECFCF",
    accent: "FF6584",
    background: "1A1A2E",
    titleColor: "FFFFFF",
    bodyColor: "E0E0E0",
    subtitleColor: "3ECFCF",
    fontFace: "Microsoft JhengHei",
    titleFontFace: "Microsoft JhengHei",
  },
  navy: {
    name: "navy",
    primary: "1565C0",
    secondary: "42A5F5",
    accent: "FFB300",
    background: "FFFFFF",
    titleColor: "1565C0",
    bodyColor: "37474F",
    subtitleColor: "78909C",
    fontFace: "Microsoft JhengHei",
    titleFontFace: "Microsoft JhengHei",
  },
  coral: {
    name: "coral",
    primary: "FF6B6B",
    secondary: "4ECDC4",
    accent: "FFE66D",
    background: "FFFFFF",
    titleColor: "2C3E50",
    bodyColor: "34495E",
    subtitleColor: "4ECDC4",
    fontFace: "Microsoft JhengHei",
    titleFontFace: "Microsoft JhengHei",
  },
  academic: {
    name: "academic",
    primary: "1A237E",
    secondary: "3949AB",
    accent: "F9A825",
    background: "FFFFFF",
    titleColor: "1A237E",
    bodyColor: "283593",
    subtitleColor: "5C6BC0",
    fontFace: "Microsoft JhengHei",
    titleFontFace: "Microsoft JhengHei",
  },
};

export function stripHash(color?: string): string | undefined {
  if (!color) return undefined;
  return color.replace(/^#/, "").toUpperCase();
}

export function resolveTheme(theme?: ThemeConfig | string): ThemeConfig {
  if (!theme) return { ...THEME_PRESETS.graphite };
  if (typeof theme === "string") {
    const preset = THEME_PRESETS[theme.toLowerCase()];
    return preset ? { ...preset } : { ...THEME_PRESETS.graphite };
  }
  const base =
    theme.name && THEME_PRESETS[theme.name.toLowerCase()]
      ? THEME_PRESETS[theme.name.toLowerCase()]
      : THEME_PRESETS.graphite;
  return { ...base, ...theme };
}

export function mergeTextStyle(
  base: TextStyle,
  override?: TextStyle
): TextStyle {
  return { ...base, ...override };
}

export function inferSlideType(slide: SlideInput): string {
  if (slide.slideType) return slide.slideType;
  const layout = (slide.layout ?? "").toLowerCase();
  if (layout.includes("title slide") && !layout.includes("content")) {
    const hasBody = slide.shapes?.some((s) => s.placeholder === "body");
    return hasBody ? "content" : "cover";
  }
  return "content";
}

/** 依主題與頁型產生預設裝飾（accent 色條、頁首帶） */
export function defaultDecorations(
  slideType: string,
  theme: ThemeConfig
): DecorationInput[] {
  const primary = stripHash(theme.primary)!;
  const accent = stripHash(theme.accent)!;
  const secondary = stripHash(theme.secondary)!;

  if (slideType === "cover" || slideType === "ending") {
    return [
      {
        type: "rect",
        role: "accentBar",
        x: 0,
        y: 5.2,
        w: 10,
        h: 0.08,
        fill: accent,
      },
    ];
  }

  if (slideType === "section") {
    return [
      {
        type: "rect",
        role: "headerBand",
        x: 0,
        y: 0,
        w: 10,
        h: 1.6,
        fill: primary,
        transparency: 0,
      },
      {
        type: "rect",
        role: "accentBar",
        x: 0,
        y: 1.6,
        w: 10,
        h: 0.06,
        fill: accent,
      },
    ];
  }

  // content
  return [
    {
      type: "rect",
      role: "accentBar",
      x: 0,
      y: 0,
      w: 0.12,
      h: 5.625,
      fill: accent,
    },
    {
      type: "rect",
      role: "headerBand",
      x: 0.12,
      y: 0,
      w: 9.88,
      h: 0.06,
      fill: secondary,
      transparency: 60,
    },
  ];
}

/** 依主題與頁型產生預設背景 */
export function defaultBackground(
  slideType: string,
  theme: ThemeConfig
): BackgroundInput | undefined {
  const primary = stripHash(theme.primary)!;
  const dark = stripHash(theme.titleColor) ?? "263238";
  const bg = stripHash(theme.background) ?? "FAFAFA";

  if (slideType === "cover" || slideType === "ending") {
    return {
      gradient: {
        type: "linear",
        angle: 135,
        stops: [
          { color: primary, position: 0 },
          { color: dark, position: 100 },
        ],
      },
    };
  }

  if (theme.background === "1A1A2E") {
    return { color: bg };
  }

  return { color: bg };
}

export function resolveSlideBackground(
  slide: SlideInput,
  slideType: string,
  theme: ThemeConfig
): BackgroundInput | undefined {
  return slide.background ?? defaultBackground(slideType, theme);
}

export function resolveSlideDecorations(
  slide: SlideInput,
  slideType: string,
  theme: ThemeConfig
): DecorationInput[] {
  return slide.decorations ?? defaultDecorations(slideType, theme);
}

export function titleStyleFor(
  slideType: string,
  theme: ThemeConfig,
  override?: TextStyle
): TextStyle {
  const isDark =
    slideType === "cover" ||
    slideType === "ending" ||
    slideType === "section" ||
    theme.background === "1A1A2E";
  return mergeTextStyle(
    {
      color: isDark ? "FFFFFF" : stripHash(theme.titleColor),
      fontSize: slideType === "cover" ? 36 : 28,
      fontFace: theme.titleFontFace ?? theme.fontFace,
      bold: true,
      align: slideType === "cover" ? "center" : "left",
    },
    override
  );
}

export function subtitleStyleFor(
  slideType: string,
  theme: ThemeConfig,
  override?: TextStyle
): TextStyle {
  const isDark = slideType === "cover" || slideType === "ending";
  return mergeTextStyle(
    {
      color: isDark
        ? stripHash(theme.subtitleColor) ?? "CCCCCC"
        : stripHash(theme.subtitleColor),
      fontSize: 18,
      fontFace: theme.fontFace,
      align: slideType === "cover" ? "center" : "left",
    },
    override
  );
}

export function bodyStyleFor(
  theme: ThemeConfig,
  override?: TextStyle
): TextStyle {
  return mergeTextStyle(
    {
      color: stripHash(theme.bodyColor),
      fontSize: 16,
      fontFace: theme.fontFace,
      align: "left",
      bulletColor: stripHash(theme.accent),
    },
    override
  );
}

/** 預設文字位置（inch，16:9 投影片 10×5.625） */
export function defaultTextPosition(
  placeholder: string,
  slideType: string
): { x: number; y: number; w: number; h: number } {
  const leftMargin = slideType === "content" || slideType === "section" ? 0.7 : 0.5;

  switch (placeholder) {
    case "title":
      if (slideType === "cover" || slideType === "ending") {
        return { x: 0.5, y: 1.8, w: 9, h: 1.5 };
      }
      if (slideType === "section") {
        return { x: 0.5, y: 0.35, w: 9, h: 1.0 };
      }
      return { x: leftMargin, y: 0.45, w: 8.5, h: 1.0 };
    case "subtitle":
      return { x: 0.5, y: 3.2, w: 9, h: 0.8 };
    case "body":
      return { x: leftMargin, y: 1.7, w: 8.5, h: 3.6 };
    default:
      return { x: leftMargin, y: 1.5, w: 8.5, h: 1 };
  }
}
