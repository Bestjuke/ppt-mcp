export type ShapeType =
  | "text"
  | "picture"
  | "table"
  | "chart"
  | "group"
  | "unknown";

export interface ShapeInfo {
  index: number;
  name: string;
  type: ShapeType;
  text?: string;
  placeholder?: string;
  imageFile?: string | null;
}

export interface SlideInfo {
  index: number;
  layout: string;
  shapes: ShapeInfo[];
  notes: string;
}

export interface PresentationInfo {
  fileName: string;
  slideCount: number;
  slides: SlideInfo[];
}

/** 文字樣式（hex 色碼不含 #） */
export interface TextStyle {
  color?: string;
  fontSize?: number;
  fontFace?: string;
  bold?: boolean;
  italic?: boolean;
  align?: "left" | "center" | "right";
  bulletColor?: string;
}

/** 位置（inch，pptxgenjs 原生單位） */
export interface PositionInch {
  x?: number;
  y?: number;
  w?: number;
  h?: number;
}

/** 投影片背景 */
export interface BackgroundInput {
  color?: string;
  gradient?: {
    type?: "linear";
    angle?: number;
    stops: Array<{ color: string; position: number }>;
  };
  image?: string;
}

/** 裝飾形狀 */
export interface DecorationInput {
  type: "rect" | "line" | "ellipse" | "roundRect";
  role?: "accentBar" | "headerBand" | "footerBand" | "custom";
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  fill?: string;
  line?: string;
  lineWidth?: number;
  transparency?: number;
}

/** 圖表資料 */
export interface ChartInput {
  chartType: "bar" | "line" | "pie" | "doughnut" | "area";
  categories: string[];
  series: Array<{ name: string; values: number[] }>;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  colors?: string[];
  showLegend?: boolean;
  showTitle?: boolean;
  title?: string;
}

/** 表格資料 */
export interface TableInput {
  rows: string[][];
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  colW?: number[];
  headerFill?: string;
  headerColor?: string;
  borderColor?: string;
}

/** 主題配色 */
export interface ThemeConfig {
  name?: string;
  primary?: string;
  secondary?: string;
  accent?: string;
  background?: string;
  titleColor?: string;
  bodyColor?: string;
  subtitleColor?: string;
  fontFace?: string;
  titleFontFace?: string;
}

export interface SlideShapeInput {
  type?: "text" | "image" | "shape" | "chart" | "table";
  placeholder?: string;
  shapeName?: string;
  shapeIndex?: number;
  text?: string;
  style?: TextStyle;
  position?: PositionInch;
  /** 形狀類型（rect, ellipse, roundRect, line 等） */
  shapeType?: string;
  fill?: string;
  line?: string;
  lineWidth?: number;
  transparency?: number;
  /** assets/ 內圖片檔名 */
  image?: string;
  chart?: ChartInput;
  table?: TableInput;
}

export interface SlideInput {
  layout?: string;
  slideType?: "cover" | "content" | "section" | "ending";
  background?: BackgroundInput;
  decorations?: DecorationInput[];
  shapes?: SlideShapeInput[];
  notes?: string;
  index?: number;
}

export interface WriteSummary {
  fileName: string;
  mode: string;
  slidesWritten: number[];
  message: string;
}

export interface PositionCm {
  left: number;
  top: number;
  width: number;
  height: number;
}
