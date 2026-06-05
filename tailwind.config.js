/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/**/*.{js,ts,jsx,tsx}'],
  theme: {
    extend: {
      fontFamily: {
        sans: ['DM Sans', 'sans-serif'],
        mono: ['Space Mono', 'monospace'],
      },
      colors: {
        navy: {
          900: '#0f1117',
          800: '#151823',
          700: '#1a1e2e',
          600: '#242838',
        },
        cyan: {
          400: '#00d4ff',
          500: '#00b8d9',
        },
      },
    },
  },
  plugins: [],
};
