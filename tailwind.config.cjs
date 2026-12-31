// Tailwind is compiled locally into www/assets/app.css by scripts/build.mjs (no CDN).
const c = v => `rgb(var(--${v}) / <alpha-value>)`;
module.exports = {
  content: ['./www/index.html'],
  // classes the app builds at runtime as text-${kind}
  safelist: ['text-good', 'text-warn', 'text-bad'],
  theme: { extend: { colors: {
    bg: c('bg'), card: c('card'), sunk: c('sunk'), line: c('line'), ink: c('ink'), mute: c('mute'), faint: c('faint'),
    accent: c('accent'), 'accent-ink': c('accent-ink'), 'accent-text': c('accent-text'),
    good: c('good'), bad: c('bad'), warn: c('warn')
  } } }
};
