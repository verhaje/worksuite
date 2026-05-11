export interface IThemeFillStyle {
  readonly type: 'none' | 'solid' | 'gradient';
  readonly color?: string;
  readonly gradientStartColor?: string;
  readonly gradientEndColor?: string;
  readonly gradientAngle?: number;
}

export interface IThemeLineStyle {
  readonly widthPx?: number;
  readonly color?: string;
  readonly borderStyle?: 'solid' | 'dashed' | 'dotted' | 'double';
  readonly dashPreset?: string;
}

export interface IThemeEffectStyle {
  readonly shadowColor?: string;
  readonly shadowOpacity?: number;
  readonly shadowOffsetX?: number;
  readonly shadowOffsetY?: number;
  readonly shadowBlurPx?: number;
}

export interface IThemeFormatScheme {
  readonly fillStyles: ReadonlyArray<IThemeFillStyle>;
  readonly lineStyles: ReadonlyArray<IThemeLineStyle>;
  readonly effectStyles: ReadonlyArray<IThemeEffectStyle>;
}