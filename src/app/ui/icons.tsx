import type { ReactNode } from 'react'

const Svg = ({ children, size = 16 }: { children: ReactNode; size?: number }) => (
  <svg width={size} height={size} viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
    {children}
  </svg>
)
const make = (d: string) => () => (
  <Svg>
    <path d={d} />
  </Svg>
)

export const Up = make('M8 13V4M4.5 7.2 8 3.7l3.5 3.5')
export const DownArrow = make('M8 3v9M4.5 8.8 8 12.3l3.5-3.5')
export const Download = make('M8 2.5v8M4.8 7.5 8 10.7l3.2-3.2M3 13.5h10')
export const Left = make('M10 3 5 8l5 5')
export const Right = make('m6 3 5 5-5 5')
export const Minus = make('M3 8h10')
export const Plus = make('M8 3v10M3 8h10')
export const Fit = make('M3 6V3h3M10 3h3v3M13 10v3h-3M6 13H3v-3')
export const Undo = make('M5.5 3 2.8 5.7l2.7 2.7M3 5.7h6.2a3.6 3.6 0 0 1 0 7.2H6')
export const Redo = make('m10.5 3 2.7 2.7-2.7 2.7M13 5.7H6.8a3.6 3.6 0 0 0 0 7.2H10')
export const Turn = make('M13 8a5 5 0 1 1-1.6-3.7M13 2.5v3h-3')
export const Close = make('m4 4 8 8M12 4l-8 8')
export const Trash = make('M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5')
export const Sliders = make('M2.5 5h6M12 5h1.5M2.5 11H4M7.500 11h6M10.200 3.300a1.700 1.700 0 1 0 0 3.400 1.700 1.700 0 0 0 0-3.400M5.700 9.300a1.700 1.700 0 1 0 0 3.400 1.700 1.700 0 0 0 0-3.400')
export const Check = make('M3 8.5l3.2 3.2L13 4.8')
export const Warning = () => (
  <Svg>
    <path d="m8 2.200 6.200 11H1.800z" />
    <path d="M8 6.600v3M8 11.600v.1" />
  </Svg>
)
export const Dash = make('M4.500 8h7')

export const Logo = () => (
  <svg width="26" height="26" viewBox="0 0 26 26" fill="none" aria-hidden="true">
    <path d="M5 8.500 14.500 4 22 11l-3.500 10.500L7 19z" stroke="currentColor" strokeWidth="2" strokeLinejoin="round" />
    <g fill="currentColor">
      <circle cx="5" cy="8.500" r="2.600" />
      <circle cx="22" cy="11" r="2.600" />
      <circle cx="7" cy="19" r="2.600" />
    </g>
  </svg>
)
