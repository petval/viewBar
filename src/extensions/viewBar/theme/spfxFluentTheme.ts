import { Theme, webDarkTheme, webLightTheme } from '@fluentui/react-components';

export interface ISpfxThemePalette {
  themePrimary?: string;
  themeDarkAlt?: string;
  themeDark?: string;
  themeDarker?: string;
  themeSecondary?: string;
  themeTertiary?: string;
  themeLight?: string;
  themeLighter?: string;
  themeLighterAlt?: string;
}

export interface ISpfxReadonlyTheme {
  isInverted?: boolean;
  palette?: ISpfxThemePalette;
}

/**
 * Adapts an SPFx ReadonlyTheme into a Fluent UI v9 Theme while preserving
 * accessible contrast and SharePoint site brand colors.
 */
export function buildFluentThemeFromSpfx(spTheme?: ISpfxReadonlyTheme): Theme {
  const baseTheme: Theme = spTheme?.isInverted ? webDarkTheme : webLightTheme;
  const palette: ISpfxThemePalette | undefined = spTheme?.palette;

  if (!palette || !palette.themePrimary) {
    return baseTheme;
  }

  const brandBackground2: string = spTheme?.isInverted
    ? palette.themeDarker || baseTheme.colorBrandBackground2
    : palette.themeLighterAlt || palette.themeLighter || baseTheme.colorBrandBackground2;

  const brandStroke1: string = palette.themePrimary;

  return {
    ...baseTheme,
    colorBrandBackground: palette.themePrimary,
    colorBrandBackgroundHover: palette.themeDarkAlt || palette.themePrimary,
    colorBrandBackgroundPressed: palette.themeDark || palette.themePrimary,
    colorBrandBackgroundSelected: palette.themeDark || palette.themePrimary,
    colorBrandBackground2: brandBackground2,
    colorBrandBackground2Hover: palette.themeLighter || brandBackground2,
    colorBrandBackground2Pressed: palette.themeLight || brandBackground2,
    colorBrandForeground1: palette.themePrimary,
    colorBrandForeground2: palette.themeDark || palette.themePrimary,
    colorBrandStroke1: brandStroke1,
    colorCompoundBrandStroke: palette.themePrimary,
    colorCompoundBrandStrokeHover: palette.themeDarkAlt || palette.themePrimary,
    colorCompoundBrandStrokePressed: palette.themeDark || palette.themePrimary
  };
}
