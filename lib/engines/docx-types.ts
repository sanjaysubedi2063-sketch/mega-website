import type { FontFeatures } from './docx-fonts';
import type { BorderSide, TabStop } from './docx-model';

/** Shared shapes for the offline Word to PDF converter: the document as read, and the marks to draw. All sizes are points. */

export type Matrix = [number, number, number, number, number, number];

export interface Gradient {
  /** Degrees clockwise, 0 is left to right. */
  angle: number;
  radial?: boolean;
  stops: Array<{ at: number; color: string; alpha: number }>;
}

export interface Span {
  font: string;
  bold: boolean;
  italic: boolean;
  size: number;
  color: string;
  features?: FontFeatures;
  background?: string;
  underline?: string;
  underlineColor?: string;
  strike?: 1 | 2;
  /** How far the letters sit above the line, for superscripts and raised text. */
  rise: number;
  /** Extra space after each letter. */
  spacing: number;
  /** Horizontal stretch, 1 is normal. */
  scale: number;
  ascent: number;
  descent: number;
  link?: string;
  frame?: BorderSide;
  /** No bundled font has these characters, so the browser draws them and they are placed as a picture. */
  painted?: boolean;
  rtl?: boolean;
}

export type Op =
  | { t: 'text'; x: number; y: number; s: string; f: Span; /** Width of the line around hollow letters. */ outline?: number }
  | { t: 'rect'; x: number; y: number; w: number; h: number; fill: string }
  | { t: 'line'; x1: number; y1: number; x2: number; y2: number; w: number; color: string; dash?: number[]; wave?: boolean }
  | {
      t: 'path';
      d: string;
      fill?: string | Gradient;
      fillAlpha?: number;
      stroke?: string;
      strokeAlpha?: number;
      w?: number;
      dash?: number[];
      m?: Matrix;
      evenOdd?: boolean;
      /** Size of the shape's box, for gradients. */
      box?: [number, number];
    }
  | { t: 'image'; x: number; y: number; w: number; h: number; key: string; alpha?: number }
  /** Drawing moved by x and y. */
  | { t: 'at'; x: number; y: number; ops: Op[] }
  | { t: 'group'; m: Matrix; ops: Op[]; clip?: string }
  | { t: 'link'; x: number; y: number; w: number; h: number; url: string }
  | { t: 'dest'; x: number; y: number; name: string }
  | { t: 'heading'; y: number; level: number; text: string };

export interface TextBox {
  blocks: Block[];
  /** Left, top, right, bottom. */
  inset: [number, number, number, number];
  anchor: 'top' | 'center' | 'bottom';
  vertical?: 'cw' | 'ccw';
  /** The shape grows with its text. */
  grows?: boolean;
  noWrap?: boolean;
  /** Text boxes that Word has linked: text that does not fit in one goes on in the next. */
  chain?: { boxes: Array<{ blocks: Block[]; width: number; height: number }>; index: number };
}

/** A picture, shape, chart or group of them. */
export interface Art {
  w: number;
  h: number;
  /** Marks relative to the top-left corner. The size is passed in because a shape can grow with its text. */
  draw?: (w: number, h: number) => Op[];
  text?: TextBox;
  /** Shapes inside a group, each with the transform from its own box to this one. */
  parts?: Array<{ m: Matrix; art: Art }>;
}

export interface AxisPosition {
  from: string;
  align?: string;
  offset?: number;
  /** Share of the reference area, 0 to 1. */
  percent?: number;
}

export interface Anchor {
  id: number;
  art: Art;
  h: AxisPosition;
  v: AxisPosition;
  wrap: 'none' | 'square' | 'tight' | 'topAndBottom';
  side: 'both' | 'left' | 'right' | 'largest';
  /** Space kept free around it: left, top, right, bottom. */
  gap: [number, number, number, number];
  polygon?: Array<[number, number]>;
  behind: boolean;
  z: number;
  /** A floating table, which goes into the text when it does not fit on the page in one piece. */
  table?: Table;
}

export interface Piece {
  kind: 'word' | 'space' | 'newline' | 'tab' | 'object' | 'anchor' | 'pageBreak' | 'columnBreak';
  span: Span;
  text: string;
  w: number;
  /** The line may end after this piece. */
  brk: boolean;
  /** A hyphen shows up only when the line ends here. */
  softHyphen?: boolean;
  tabAlign?: 'left' | 'center' | 'right';
  object?: { w: number; ascent: number; descent: number; art: Art };
  anchor?: Anchor;
  note?: string;
  field?: 'PAGE' | 'NUMPAGES' | 'SECTIONPAGES';
}

export interface ParaBox {
  key: string;
  fill?: string;
  left?: BorderSide;
  right?: BorderSide;
  top?: BorderSide;
  bottom?: BorderSide;
  between?: BorderSide;
}

export interface Par {
  type: 'par';
  pieces: Piece[];
  left: number;
  right: number;
  first: number;
  align: 'left' | 'center' | 'right' | 'justify';
  line?: number;
  lineRule?: 'auto' | 'exact' | 'atLeast';
  tabs: TabStop[];
  before: number;
  after: number;
  keepNext: boolean;
  keepLines: boolean;
  widow: boolean;
  breakBefore: boolean;
  bidi: boolean;
  snapToGrid: boolean;
  /** Formatting of the paragraph mark, which gives an empty paragraph its height. */
  mark: Span;
  box?: ParaBox;
  joinsPrev?: boolean;
  joinsNext?: boolean;
  bookmarks?: string[];
  heading?: { level: number; text: string };
  /** Last paragraph of this section. */
  endsSection?: number;
  /** Set only to satisfy the file format; takes no room. */
  filler?: boolean;
  lines?: Map<string, unknown>;
}

export interface Cell {
  col: number;
  span: number;
  rowSpan: number;
  blocks: Block[];
  /** Left, top, right, bottom. */
  pad: [number, number, number, number];
  left?: BorderSide;
  top?: BorderSide;
  right?: BorderSide;
  bottom?: BorderSide;
  fill?: string;
  align: 'top' | 'center' | 'bottom';
  direction?: 'cw' | 'ccw';
}

export interface Row {
  cells: Cell[];
  height: number;
  exact: boolean;
  cantSplit: boolean;
  keepNext: boolean;
  /** The first paragraph asks for a new page. */
  breakBefore: boolean;
}

export interface Table {
  type: 'table';
  widths: number[];
  x: number;
  align: 'left' | 'center' | 'right';
  rows: Row[];
  headerRows: number;
  laid?: Map<string, unknown>;
}

export type Block = Par | Table;

export interface Section {
  width: number;
  height: number;
  /** Left, top, right, bottom. */
  margins: [number, number, number, number];
  headerDist: number;
  footerDist: number;
  /** A negative top or bottom margin in Word means the text does not move for a tall header or footer. */
  fixedTop: boolean;
  fixedBottom: boolean;
  start: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn';
  columns: Array<{ w: number; gap: number }>;
  columnLine: boolean;
  /** Distance between the lines of the document grid. */
  grid?: number;
  /** Columns run from right to left. */
  rtl: boolean;
  vAlign: 'top' | 'center' | 'bottom';
  titlePage: boolean;
  headers: Record<'default' | 'first' | 'even', Block[] | null>;
  footers: Record<'default' | 'first' | 'even', Block[] | null>;
  pageStart?: number;
  pageFormat: string;
  borders?: { sides: Partial<Record<'left' | 'top' | 'right' | 'bottom', BorderSide>>; fromPage: boolean; pages: string; inFront: boolean };
}

export interface DocumentBody {
  blocks: Block[];
  sections: Section[];
  notes: Map<string, Block[]>;
  background?: string;
  settings: { defaultTab: number; compat: number; collapseSpacing: boolean; evenAndOdd: boolean; stretchBrokenLines: boolean; mirrorMargins?: boolean; splitPageBreak?: boolean };
}
