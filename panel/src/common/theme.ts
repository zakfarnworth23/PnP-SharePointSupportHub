import type * as React from 'react';
import { createTheme, type Theme } from '@fluentui/react/lib/Theme';

export type Appearance = 'Auto' | 'Light' | 'Dark';
export const FALLBACK_ACCENT: string = '#0f6cbd';

export interface IHubTheme {
  dark: boolean;
  /** For Fluent controls. */
  fluent: Theme;
  /** CSS variables used by SupportHub.module.scss. */
  vars: React.CSSProperties;
}

type Rgb = [number, number, number];

export function isColour(value: string | undefined): value is string {
  return /^#[0-9a-f]{6}$/i.test(value || '');
}

const toRgb = (hex: string): Rgb => [1, 3, 5].map(i => parseInt(hex.substring(i, i + 2), 16)) as Rgb;

/** Blends two colours; 0 gives the first and 1 the second. */
export function mix(from: string, to: string, amount: number): string {
  const [a, b] = [toRgb(from), toRgb(to)];
  return `#${a.map((channel, i) => (256 + Math.round(channel + (b[i] - channel) * amount)).toString(16).substring(1)).join('')}`;
}

function luminance(hex: string): number {
  const [r, g, b] = toRgb(hex).map(channel => {
    const value: number = channel / 255;
    return value <= 0.03928 ? value / 12.92 : Math.pow((value + 0.055) / 1.055, 2.4);
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

export function contrast(a: string, b: string): number {
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (light + 0.05) / (dark + 0.05);
}

/** Moves a colour towards black or white until text in it is easy to read on the background. */
export function readable(colour: string, background: string): string {
  const target: string = luminance(background) > 0.4 ? '#000000' : '#ffffff';
  let result: string = colour;
  for (let amount: number = 0; amount <= 1 && contrast(result, background) < 4.5; amount += 0.05) {
    result = mix(colour, target, amount);
  }
  return result;
}

/** The colours of the SharePoint page. */
function pageTheme(): Record<string, string> {
  return (window as unknown as { __themeState__?: { theme?: Record<string, string> } }).__themeState__?.theme || {};
}

export function isDark(appearance: Appearance): boolean {
  if (appearance !== 'Auto') {
    return appearance === 'Dark';
  }
  const background: string | undefined = pageTheme().white;
  return (isColour(background) && luminance(background) < 0.2)
    || !!window.matchMedia?.('(prefers-color-scheme: dark)').matches;
}

/** Any brand colour works: it is adjusted where needed so that text stays readable in both modes. */
export function createHubTheme(accentSetting: string, dark: boolean): IHubTheme {
  const fromPage: string = pageTheme().themePrimary;
  const base: string = isColour(accentSetting) ? accentSetting : isColour(fromPage) ? fromPage : FALLBACK_ACCENT;
  const page: string = dark ? '#1f1f1f' : '#ffffff';
  const card: string = page;
  const text: string = dark ? '#f5f5f5' : '#242424';
  const subtext: string = dark ? '#b8b8b8' : '#5c5c5c';
  const field: string = dark ? '#8a8a8a' : '#605e5c';
  const accent: string = readable(base, page);
  const onAccent: string = contrast('#ffffff', accent) >= 4.5 ? '#ffffff' : '#14161a';
  const hover: string = mix(accent, dark ? '#ffffff' : '#000000', 0.12);
  const tint: string = mix(card, accent, dark ? 0.18 : 0.1);

  return {
    dark,
    vars: {
      '--hub-page': page,
      '--hub-card': card,
      '--hub-text': text,
      '--hub-subtext': subtext,
      '--hub-line': dark ? '#3d3d3d' : '#e5e5e5',
      '--hub-accent': accent,
      '--hub-on-accent': onAccent,
      '--hub-hover': hover,
      '--hub-tint': tint,
      colorScheme: dark ? 'dark' : 'light'
    } as React.CSSProperties,
    fluent: createTheme({
      isInverted: dark,
      palette: {
        themePrimary: accent,
        themeDarkAlt: hover,
        themeDark: hover,
        themeDarker: hover,
        themeSecondary: accent,
        themeTertiary: mix(card, accent, 0.6),
        themeLight: mix(card, accent, 0.3),
        themeLighter: tint,
        themeLighterAlt: tint,
        white: card,
        black: text,
        neutralDark: text,
        neutralPrimary: text,
        neutralPrimaryAlt: text,
        neutralSecondary: subtext,
        neutralSecondaryAlt: field,
        neutralTertiary: field,
        neutralTertiaryAlt: mix(card, text, 0.25),
        neutralQuaternary: mix(card, text, 0.18),
        neutralQuaternaryAlt: mix(card, text, 0.14),
        neutralLight: mix(card, text, 0.12),
        neutralLighter: mix(card, text, 0.07),
        neutralLighterAlt: mix(card, text, 0.04)
      },
      semanticColors: {
        bodyBackground: page,
        inputBorder: field,
        inputBackground: card,
        primaryButtonText: onAccent,
        primaryButtonTextHovered: onAccent,
        primaryButtonTextPressed: onAccent,
        errorText: dark ? '#ff99a4' : '#b10e1c'
      }
    })
  };
}
