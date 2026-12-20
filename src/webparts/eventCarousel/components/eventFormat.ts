import { ICarouselEvent } from "../services/eventSources";

const sameDay = (a: Date, b: Date): boolean =>
  a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();

const dayLabel = (d: Date): string => d.toLocaleDateString(undefined, { weekday: "short", day: "numeric", month: "short" });
const longDayLabel = (d: Date): string => d.toLocaleDateString(undefined, { weekday: "long", day: "numeric", month: "long", year: "numeric" });
const timeLabel = (d: Date): string => d.toLocaleTimeString(undefined, { hour: "numeric", minute: "2-digit" });

export const monthShort = (d: Date): string => d.toLocaleDateString(undefined, { month: "short" });

/** Short "when" line for a card. */
export function whenShort(event: ICarouselEvent): string {
  const { start, end, allDay } = event;
  if (allDay) {
    return sameDay(start, end) ? `${dayLabel(start)} · All day` : `${dayLabel(start)} – ${dayLabel(end)}`;
  }
  return sameDay(start, end)
    ? `${dayLabel(start)} · ${timeLabel(start)} – ${timeLabel(end)}`
    : `${dayLabel(start)}, ${timeLabel(start)} – ${dayLabel(end)}, ${timeLabel(end)}`;
}

/** Full "when" line for the details dialog. */
export function whenLong(event: ICarouselEvent): string {
  const { start, end, allDay } = event;
  if (allDay) {
    return sameDay(start, end) ? `${longDayLabel(start)} (all day)` : `${longDayLabel(start)} – ${longDayLabel(end)}`;
  }
  return sameDay(start, end)
    ? `${longDayLabel(start)}, ${timeLabel(start)} – ${timeLabel(end)}`
    : `${longDayLabel(start)}, ${timeLabel(start)} – ${longDayLabel(end)}, ${timeLabel(end)}`;
}

/** "Happening now", "Today" or "Tomorrow"; empty for later events. */
export function relativeTag(event: ICarouselEvent, now: Date = new Date()): string {
  if (!event.allDay && event.start.getTime() <= now.getTime() && event.end.getTime() >= now.getTime()) return "Happening now";
  if (sameDay(event.start, now) || (event.allDay && event.start <= now && event.end >= new Date(now.getFullYear(), now.getMonth(), now.getDate()))) return "Today";
  const tomorrow = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
  if (sameDay(event.start, tomorrow)) return "Tomorrow";
  return "";
}

/** A darker shade of a hex colour, for the card gradient. */
export function shade(hex: string, amount: number = 0.35): string {
  const value = hex.replace("#", "");
  const full = value.length === 3 ? value.split("").map((c) => c + c).join("") : value;
  const n = parseInt(full, 16);
  if (isNaN(n)) return hex;
  const channel = (shift: number): number => Math.round(((n >> shift) & 255) * (1 - amount));
  return `rgb(${channel(16)}, ${channel(8)}, ${channel(0)})`;
}
