// Ready-made presentations for File ▸ New: a blank deck in each theme, plus starter decks with content.
import { SIZE_16_9, clone, type Presentation } from "../model";
import { THEMES, themeById } from "../themes";
import { newSlide } from "../layouts";
import { slideFromSpec, type SlideSpec } from "../specs";

export interface Template {
  id: string;
  name: string;
  description: string;
  theme: string;
  slides: SlideSpec[];
}

export const TEMPLATES: Template[] = [
  {
    id: "pitch",
    name: "Pitch deck",
    description: "Problem, solution, market and the ask",
    theme: "bold",
    slides: [
      { layout: "title", title: "Company name", subtitle: "One line that says what you do" },
      { layout: "content", title: "The problem", bullets: ["Who has the problem", "How they deal with it today", "What it costs them"] },
      { layout: "content", title: "Our solution", bullets: ["What we built", "Why it works better", "What customers say"] },
      { layout: "bigNumber", number: "£2.4bn", title: "Market opportunity in the UK" },
      { layout: "two", title: "How we make money", left: ["Pricing", "Customers so far"], right: ["Costs", "Path to profit"] },
      { layout: "content", title: "Team", bullets: ["Founder — background", "Co-founder — background", "Advisers"] },
      { layout: "section", title: "The ask", subtitle: "How much we're raising and what it pays for" },
    ],
  },
  {
    id: "project",
    name: "Project update",
    description: "Status, progress, risks and next steps",
    theme: "ocean",
    slides: [
      { layout: "title", title: "Project update", subtitle: "Team name · Month year" },
      { layout: "content", title: "Summary", bullets: ["Overall status: on track", "Key achievement this period", "Decision needed"] },
      { layout: "two", title: "Progress", left: ["Done", ["Milestone one", "Milestone two"]], right: ["Next", ["Milestone three", "Milestone four"]] },
      { layout: "content", title: "Risks and issues", bullets: ["Risk — owner — mitigation", "Issue — owner — action"] },
      { layout: "bigNumber", number: "82%", title: "of the budget spent, 85% of the work done" },
      { layout: "content", title: "Next steps", bullets: ["Action — owner — date", "Action — owner — date"] },
    ],
  },
  {
    id: "training",
    name: "Training session",
    description: "Objectives, sections, a quiz and a recap",
    theme: "forest",
    slides: [
      { layout: "title", title: "Training session title", subtitle: "Presenter name" },
      { layout: "content", title: "By the end of this session you will", bullets: ["Understand…", "Be able to…", "Know where to…"] },
      { layout: "section", title: "Part one", subtitle: "Topic" },
      { layout: "content", title: "Key point", bullets: ["Explanation", "Example", "Tip"] },
      { layout: "quote", quote: "A memorable quote that sums up the idea", attribution: "Someone wise" },
      { layout: "content", title: "Quick quiz", bullets: ["Question one?", "Question two?", "Question three?"] },
      { layout: "content", title: "Recap", bullets: ["What we covered", "Where to find help", "Questions"] },
    ],
  },
  {
    id: "lesson",
    name: "Lesson",
    description: "A classroom lesson with starter and plenary",
    theme: "mint",
    slides: [
      { layout: "title", title: "Lesson title", subtitle: "Subject · Year group" },
      { layout: "content", title: "Learning objectives", bullets: ["I can…", "I can…", "I can…"] },
      { layout: "content", title: "Starter", bullets: ["A quick question to get thinking"] },
      { layout: "two", title: "Main activity", left: ["Task", ["Step one", "Step two"]], right: ["Success criteria", ["Criterion one", "Criterion two"]] },
      { layout: "content", title: "Plenary", bullets: ["What did we learn today?", "One thing to remember"] },
    ],
  },
  {
    id: "report",
    name: "Quarterly report",
    description: "Results, highlights and the plan ahead",
    theme: "slate",
    slides: [
      { layout: "title", title: "Quarterly report", subtitle: "Q1 · Year" },
      { layout: "bigNumber", number: "+18%", title: "revenue growth on last quarter" },
      { layout: "content", title: "Highlights", bullets: ["Highlight one", "Highlight two", "Highlight three"] },
      { layout: "two", title: "What went well, what didn't", left: ["Went well"], right: ["Didn't go well"] },
      { layout: "content", title: "Priorities for next quarter", bullets: ["Priority one", "Priority two", "Priority three"] },
    ],
  },
];

/** A new presentation from a template, or a blank one in a theme. */
export function buildFromTemplate(t: Template | { theme: string }, size = SIZE_16_9): Presentation {
  const pres: Presentation = { ...size, theme: clone(themeById(t.theme)), slides: [] };
  if ("slides" in t) pres.slides = t.slides.map((s) => slideFromSpec(s, pres));
  else pres.slides = [newSlide("title", pres)];
  return pres;
}

export const BLANKS = THEMES.map((t) => ({ id: `blank-${t.id}`, name: t.id === "office" ? "Blank presentation" : t.name, theme: t.id }));
