import type { AiExpertId } from '../api';

// Original vector portraits. No remote avatar or font service is needed.
const portraits = {
  word:        ['#d1e5ff', '#3159a6', '#f5bd93', '#392e39', 'bob', true],
  sheet:       ['#b8ecdc', '#176652', '#f5bd8e', '#242e40', 'part', true],
  slide:       ['#ffe0c0', '#c45139', '#f5b98f', '#68372c', 'bun', false],
  pdf:         ['#ffd5dc', '#88394f', '#efaf82', '#292334', 'wave', true],
  charts:      ['#c6d9ff', '#484ba9', '#ffcfab', '#2d2845', 'bob', false],
  formulas:    ['#ffdfad', '#6c4353', '#efae80', '#5b3229', 'wave', true],
  cleaning:    ['#ded3ff', '#5943a0', '#f5ba91', '#432c37', 'bun', true],
  variance:    ['#b8e7f5', '#215e89', '#c78257', '#292332', 'crop', false],
  minutes:     ['#f6d6fa', '#854486', '#d89668', '#352137', 'bun', true],
  polish:      ['#ffdcba', '#ac573e', '#ffca99', '#563443', 'bob', false],
  sop:         ['#beece8', '#156c75', '#e9aa77', '#293244', 'part', false],
  story:       ['#f1d5fb', '#8f4780', '#e8a476', '#372737', 'wave', true],
  speaker:     ['#c2dffa', '#224781', '#b97652', '#2e2030', 'crop', false],
  layout:      ['#b7ead8', '#197563', '#ffcdac', '#492d34', 'bob', true],
  triage:      ['#e7d8ff', '#695897', '#f7c79c', '#50313b', 'part', true],
  notes:       ['#ffdfa9', '#a04835', '#f3b486', '#4f2831', 'bun', false],
  review:      ['#ffcfdb', '#ae405e', '#ffccaa', '#4f2937', 'bob', true],
  briefing:    ['#c5dbf9', '#243f68', '#efa977', '#28253a', 'part', false],
  actions:     ['#fce5a7', '#a25c1b', '#ce845b', '#392035', 'bun', false],
  translation: ['#c5eddc', '#1c7463', '#ffcca2', '#4d3034', 'wave', false],
} as const satisfies Record<AiExpertId, readonly [string, string, string, string, string, boolean]>;

const haircuts = {
  part: 'M14 24Q10 18 14 13L11 12Q18 5 27 7Q36 6 37 16Q38 21 35 24L33 16Q30 16 28 13Q23 18 16 18Z',
  bob: 'M13 25Q10 7 24 7Q38 6 36 25L33 21L30 14L29 18Q23 19 18 16L16 22Z',
  bun: 'M13 25Q9 8 23 8Q38 6 36 25L33 21Q29 20 26 14Q22 18 16 19L15 24Z',
  wave: 'M13 24Q9 22 11 17Q7 10 15 10Q18 4 23 7Q29 3 32 9Q41 9 37 19L35 24L33 17Q29 19 27 14Q22 19 16 17Z',
  crop: 'M13 23Q9 17 14 10Q23 3 33 10Q39 14 35 23L33 16Q24 13 16 16L15 23Z',
};

export function ExpertAvatar({ id }: { id: AiExpertId }) {
  const [background, jacket, skin, hair, style, glasses] = portraits[id];
  return (
    <svg viewBox="0 0 48 48" width="42" height="42" className="expert-avatar" aria-hidden="true">
      <rect width="48" height="48" fill={background} />
      <path d="M0 33L48 9V48H0Z" fill={jacket} opacity=".1" />
      {style === 'bob' && <path d="M10 34Q13 28 12 19C12 2 36 2 36 19Q35 30 39 34Q24 40 10 34Z" fill={hair} />}
      {style === 'bun' && <circle cx="28" cy="8" r="7" fill={hair} />}
      <path d="M4 50Q6 37 20 35H28Q42 37 44 50" fill={jacket} />
      <path d="M15 36L24 49L33 36L28 34H20Z" fill="#fff" />
      <path d="M20 29H28V36L24 40L20 36Z" fill={skin} />
      <path d="M20 32L28 31V34L20 36Z" fill={hair} opacity=".18" />
      <g fill={skin}>
        <circle cx="14" cy="23" r="3" /><circle cx="34" cy="23" r="3" />
        <path d="M14 20Q14 9 24 9Q34 9 34 20V24Q33 32 24 34Q15 33 14 24Z" />
      </g>
      <path d={haircuts[style]} fill={hair} />
      <g fill={hair}>
        <ellipse cx="19.5" cy="23" rx="1.05" ry="1.55" /><ellipse cx="28.5" cy="23" rx="1.05" ry="1.55" />
      </g>
      <g fill="none" strokeLinecap="round">
        <path d="M17.5 20Q19 19 21 20M27 20Q29 19 30.5 20" stroke={hair} strokeWidth="1.1" />
        <path d="M22 28Q24 30 26 28" stroke="#924136" strokeWidth="1.25" />
        {glasses && (
          <g stroke="#282a3e" strokeWidth="1.1">
            <circle cx="19" cy="23.5" r="3.6" /><circle cx="29" cy="23.5" r="3.6" />
            <path d="M22.6 23H25.4M14 22L15.5 23M32.5 23L34 22" />
          </g>
        )}
      </g>
      <path d="M14 37L20 47L11 41ZM34 37L28 47L37 41Z" fill="#fff" opacity=".2" />
    </svg>
  );
}
