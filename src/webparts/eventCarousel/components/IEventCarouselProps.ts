import { WebPartContext } from "@microsoft/sp-webpart-base";
import { IEventQuery, ISourceStatus } from "../services/eventSources";

export interface IEventLoadSummary {
  statuses: ISourceStatus[];
  eventCount: number;
}

export interface IEventCarouselProps {
  context: WebPartContext;
  /** Heading above the carousel. Empty hides it. */
  title: string;
  /** Most cards shown side by side; fewer on narrow sections. */
  slidesCount: number;
  query: IEventQuery;
  /** Changes whenever the query changes, to trigger a reload. */
  queryKey: string;
  /** "See all" target. Empty falls back to this site's events list. */
  allEventsUrl: string;
  showAddEvent: boolean;
  /** Page is in edit mode: show configuration notices to the editor. */
  isEditMode: boolean;
  onLoaded?: (summary: IEventLoadSummary) => void;
}
