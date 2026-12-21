// Slides described as simple data (by the AI assistant and the templates) turned into real slides.
import type { LayoutId, Para, Presentation, Slide, TextEl } from "./model";
import { newSlide } from "./layouts";

export interface SlideSpec {
  layout?: string;
  title?: string;
  subtitle?: string;
  bullets?: (string | string[])[];
  left?: (string | string[])[];
  right?: (string | string[])[];
  quote?: string;
  attribution?: string;
  number?: string;
  notes?: string;
}

export function bulletParas(items: (string | string[])[] | undefined): Para[] {
  const out: Para[] = [];
  for (const it of items ?? []) {
    if (Array.isArray(it)) for (const sub of it) out.push({ runs: [{ text: String(sub).replace(/^[-•*]\s*/, "") }], level: 1 });
    else {
      const m = /^(\s*)[-•*]?\s*(.*)$/.exec(String(it))!;
      out.push({ runs: [{ text: m[2] }], level: m[1].length >= 2 ? 1 : undefined });
    }
  }
  return out.length ? out : [{ runs: [] }];
}

export const LAYOUT_ALIASES: Record<string, LayoutId> = {
  title: "title", section: "section", content: "content", bullets: "content", two: "two", "two-column": "two", twocolumn: "two",
  comparison: "comparison", quote: "quote", bignumber: "bigNumber", "big-number": "bigNumber", number: "bigNumber", titleonly: "titleOnly", caption: "caption",
};

/** Turns one AI slide description into a slide. */
export function slideFromSpec(spec: SlideSpec, pres: Presentation): Slide {
  const layout: LayoutId = LAYOUT_ALIASES[(spec.layout ?? "").toLowerCase().replace(/\s+/g, "")] ?? (spec.left || spec.right ? "two" : spec.quote ? "quote" : spec.bullets?.length ? "content" : "section");
  const slide = newSlide(layout, pres);
  const set = (role: string, paras: Para[]) => {
    const el = slide.els.find((e) => e.ph === role) as TextEl | undefined;
    if (el) el.text = { ...el.text, paras };
  };
  const plain = (t: string | undefined) => (t ?? "").split("\n").map((l) => ({ runs: l ? [{ text: l }] : [] }));
  switch (layout) {
    case "title":
      set("ctrTitle", plain(spec.title));
      set("subTitle", plain(spec.subtitle ?? (spec.bullets ?? []).flat().join("\n")));
      break;
    case "section":
      set("title", plain(spec.title));
      set("body", plain(spec.subtitle ?? (spec.bullets ?? []).flat().join("\n")));
      break;
    case "two":
    case "comparison":
      set("title", plain(spec.title));
      set("body", bulletParas(spec.left ?? spec.bullets?.slice(0, Math.ceil((spec.bullets?.length ?? 0) / 2))));
      set("body2", bulletParas(spec.right ?? spec.bullets?.slice(Math.ceil((spec.bullets?.length ?? 0) / 2))));
      break;
    case "quote":
      set("body", plain(spec.quote ? `“${spec.quote.replace(/^["“]|["”]$/g, "")}”` : spec.title));
      set("caption", plain(spec.attribution ? `— ${spec.attribution.replace(/^[—-]\s*/, "")}` : ""));
      break;
    case "bigNumber":
      set("title", plain(spec.number ?? spec.title));
      set("body", plain(spec.subtitle ?? (spec.number ? spec.title : (spec.bullets ?? []).flat().join("\n"))));
      break;
    default:
      set("title", plain(spec.title));
      set("body", bulletParas(spec.bullets));
  }
  if (spec.notes) slide.notes = spec.notes;
  return slide;
}

