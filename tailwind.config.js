/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/**/*.{js,jsx}'],
  theme: { extend: {} },
  // The app builds some class names at runtime (e.g. `text-${tone}-400`,
  // `text-${tone}-100`). Tailwind can't see those in source, so it would purge
  // them. Safelist the bounded set of colors/shades used dynamically.
  safelist: [
    {
      pattern: /(text|bg|border)-(emerald|amber|rose|sky|zinc|indigo|teal)-(100|200|300|400|500|600)/
    }
  ],
  plugins: []
};
