import * as React from "react";
import { Icon } from "office-ui-fabric-react/lib/Icon";
import { MessageBar, MessageBarType } from "office-ui-fabric-react/lib/MessageBar";
import styles from "./EventCarousel.module.scss";
import { IEventCarouselProps } from "./IEventCarouselProps";
import EventDialog from "./EventDialog";
import { ICarouselEvent, ISourceStatus, loadCarouselEvents, downloadIcs } from "../services/eventSources";
import { monthShort, relativeTag, shade, whenShort } from "./eventFormat";

interface IEventCarouselState {
  loading: boolean;
  events: ICarouselEvent[];
  statuses: ISourceStatus[];
  addEventUrl: string;
  siteEventsUrl: string;
  selected: ICarouselEvent | null;
  visibleCount: number;
  canScrollBack: boolean;
  canScrollForward: boolean;
}

/** Narrowest a card may get before fewer cards are shown side by side. */
const MIN_CARD_WIDTH = 230;
const CARD_GAP = 16;

export default class EventCarousel extends React.Component<IEventCarouselProps, IEventCarouselState> {
  private rootRef = React.createRef<HTMLDivElement>();
  private trackRef = React.createRef<HTMLDivElement>();
  private resizeObserver: any = null;
  private reloadTimer: number | undefined;
  private loadSeq = 0;
  private unmounted = false;

  constructor(props: IEventCarouselProps) {
    super(props);
    this.state = {
      loading: true,
      events: [],
      statuses: [],
      addEventUrl: "",
      siteEventsUrl: "",
      selected: null,
      visibleCount: Math.max(1, props.slidesCount || 3),
      canScrollBack: false,
      canScrollForward: false
    };
  }

  public componentDidMount(): void {
    this.measure();
    const RO = (window as any).ResizeObserver;
    if (RO && this.rootRef.current) {
      this.resizeObserver = new RO(() => this.measure());
      this.resizeObserver.observe(this.rootRef.current);
    } else {
      window.addEventListener("resize", this.measure);
    }
    this.load().catch(() => undefined);
  }

  public componentDidUpdate(prev: IEventCarouselProps): void {
    if (prev.queryKey !== this.props.queryKey) {
      // Typing in the property pane changes the query on every key press; wait for a pause.
      window.clearTimeout(this.reloadTimer);
      this.reloadTimer = window.setTimeout(() => this.load().catch(() => undefined), 600);
    }
    if (prev.slidesCount !== this.props.slidesCount) this.measure();
  }

  public componentWillUnmount(): void {
    this.unmounted = true;
    window.clearTimeout(this.reloadTimer);
    if (this.resizeObserver) this.resizeObserver.disconnect();
    window.removeEventListener("resize", this.measure);
  }

  private measure = (): void => {
    const width = this.rootRef.current ? this.rootRef.current.clientWidth : 0;
    const max = Math.max(1, Math.min(6, Number(this.props.slidesCount) || 3));
    const fits = width > 0 ? Math.max(1, Math.floor((width + CARD_GAP) / (MIN_CARD_WIDTH + CARD_GAP))) : max;
    const visibleCount = Math.min(max, fits);
    if (visibleCount !== this.state.visibleCount) {
      this.setState({ visibleCount }, this.updateScrollButtons);
    } else {
      this.updateScrollButtons();
    }
  };

  private async load(): Promise<void> {
    const seq = ++this.loadSeq;
    this.setState({ loading: true });
    try {
      const result = await loadCarouselEvents(this.props.context, this.props.query);
      if (this.unmounted || seq !== this.loadSeq) return;
      this.setState(
        { loading: false, events: result.events, statuses: result.statuses, addEventUrl: result.addEventUrl, siteEventsUrl: result.siteEventsUrl },
        () => {
          if (this.trackRef.current) this.trackRef.current.scrollLeft = 0;
          this.updateScrollButtons();
        }
      );
      if (this.props.onLoaded) this.props.onLoaded({ statuses: result.statuses, eventCount: result.events.length });
    } catch (error) {
      if (this.unmounted || seq !== this.loadSeq) return;
      const statuses: ISourceStatus[] = [{ kind: "SharePoint", name: "Events", ok: false, count: 0, message: String((error as any)?.message || error) }];
      this.setState({ loading: false, events: [], statuses });
      if (this.props.onLoaded) this.props.onLoaded({ statuses, eventCount: 0 });
    }
  }

  private updateScrollButtons = (): void => {
    const track = this.trackRef.current;
    if (!track) {
      if (this.state.canScrollBack || this.state.canScrollForward) this.setState({ canScrollBack: false, canScrollForward: false });
      return;
    }
    const canScrollBack = track.scrollLeft > 2;
    const canScrollForward = track.scrollLeft + track.clientWidth < track.scrollWidth - 2;
    if (canScrollBack !== this.state.canScrollBack || canScrollForward !== this.state.canScrollForward) {
      this.setState({ canScrollBack, canScrollForward });
    }
  };

  private scrollBy(direction: 1 | -1): void {
    const track = this.trackRef.current;
    if (!track) return;
    track.scrollBy({ left: direction * (track.clientWidth + CARD_GAP), behavior: "smooth" });
  }

  private onCardKeyDown(event: React.KeyboardEvent, item: ICarouselEvent): void {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      this.setState({ selected: item });
    }
  }

  private renderHeader(): JSX.Element {
    const { title, showAddEvent, allEventsUrl } = this.props;
    const seeAll = allEventsUrl || this.state.siteEventsUrl;
    const showAdd = showAddEvent && !!this.state.addEventUrl;
    return (
      <div className={styles.header}>
        {title ? <h2 className={styles.heading}>{title}</h2> : <span />}
        <div className={styles.actions}>
          {showAdd && (
            <a className={styles.primaryAction} href={this.state.addEventUrl} target="_blank" rel="noopener noreferrer">
              <Icon iconName="Add" /> Add event
            </a>
          )}
          <button
            type="button"
            className={styles.iconAction}
            onClick={() => this.load().catch(() => undefined)}
            title="Refresh"
            aria-label="Refresh events"
            disabled={this.state.loading}
          >
            <Icon iconName="Refresh" />
          </button>
          {seeAll && (
            <a className={styles.linkAction} href={seeAll} target="_blank" rel="noopener noreferrer">
              See all
            </a>
          )}
        </div>
      </div>
    );
  }

  private renderNotices(): JSX.Element | null {
    if (!this.props.isEditMode) return null;
    const problems = this.state.statuses.filter((status) => !status.ok || status.message);
    if (problems.length === 0) return null;
    return (
      <div className={styles.notices}>
        {problems.map((status, index) => (
          <MessageBar key={index} messageBarType={status.ok ? MessageBarType.info : MessageBarType.warning} isMultiline>
            <strong>{status.kind === "Outlook" ? "Outlook" : "SharePoint"}: {status.name}.</strong> {status.message}
          </MessageBar>
        ))}
        <div className={styles.noticeHint}>Only editors see these notes. Readers see the events that loaded.</div>
      </div>
    );
  }

  private renderSkeleton(): JSX.Element {
    const cards = Array.from({ length: this.state.visibleCount }, (_, index) => index);
    return (
      <div className={styles.track} aria-busy="true" aria-label="Loading events">
        {cards.map((index) => (
          <div key={index} className={`${styles.card} ${styles.skeleton}`} style={this.cardSizeStyle()}>
            <div className={styles.skeletonMedia} />
            <div className={styles.cardBody}>
              <div className={styles.skeletonLine} style={{ width: "80%" }} />
              <div className={styles.skeletonLine} style={{ width: "60%" }} />
              <div className={styles.skeletonLine} style={{ width: "40%" }} />
            </div>
          </div>
        ))}
      </div>
    );
  }

  private renderEmpty(): JSX.Element {
    const anyFailed = this.state.statuses.some((status) => !status.ok);
    return (
      <div className={styles.empty}>
        <Icon iconName="Calendar" className={styles.emptyIcon} />
        <div className={styles.emptyTitle}>No upcoming events</div>
        <div className={styles.emptyText}>
          {this.props.isEditMode && anyFailed
            ? "Some calendars could not be loaded. See the notes above."
            : `Nothing is scheduled in the next ${this.props.query.daysAhead} days.`}
        </div>
      </div>
    );
  }

  private cardSizeStyle(): React.CSSProperties {
    const n = this.state.visibleCount;
    return { flex: `0 0 calc((100% - ${(n - 1) * CARD_GAP}px) / ${n})` };
  }

  private renderCard(item: ICarouselEvent): JSX.Element {
    const tag = relativeTag(item);
    return (
      <div
        key={item.key}
        className={styles.card}
        style={this.cardSizeStyle()}
        role="button"
        tabIndex={0}
        aria-label={`${item.title}, ${whenShort(item)}`}
        onClick={() => this.setState({ selected: item })}
        onKeyDown={(e) => this.onCardKeyDown(e, item)}
      >
        <div className={styles.media} style={{ background: `linear-gradient(135deg, ${item.color}, ${shade(item.color)})` }}>
          {item.bannerUrl && (
            <img
              className={styles.mediaImage}
              src={item.bannerUrl}
              alt=""
              loading="lazy"
              onError={(e) => ((e.target as HTMLImageElement).style.display = "none")}
            />
          )}
          <div className={styles.dateBadge} aria-hidden="true">
            <span className={styles.dateMonth} style={{ color: item.color }}>{monthShort(item.start)}</span>
            <span className={styles.dateDay}>{item.start.getDate()}</span>
          </div>
          {tag && <span className={styles.tag}>{tag}</span>}
        </div>
        <div className={styles.cardBody}>
          <div className={styles.cardTitle} title={item.title}>{item.title}</div>
          <div className={styles.meta}>
            <Icon iconName="Clock" className={styles.metaIcon} />
            <span>{whenShort(item)}</span>
          </div>
          {item.location && (
            <div className={styles.meta} title={item.location}>
              <Icon iconName="POI" className={styles.metaIcon} />
              <span className={styles.ellipsis}>{item.location}</span>
            </div>
          )}
        </div>
        <div className={styles.cardFooter}>
          <span className={styles.source} title={item.sourceName}>
            <span className={styles.sourceDot} style={{ background: item.color }} />
            <span className={styles.ellipsis}>{item.sourceName}</span>
          </span>
          <button
            type="button"
            className={styles.iconAction}
            title="Add to my calendar"
            aria-label={`Add ${item.title} to my calendar`}
            onClick={(e) => {
              e.stopPropagation();
              downloadIcs(item);
            }}
          >
            <Icon iconName="AddEvent" />
          </button>
        </div>
      </div>
    );
  }

  public render(): React.ReactElement<IEventCarouselProps> {
    const { loading, events, selected, canScrollBack, canScrollForward } = this.state;
    return (
      <div className={styles.eventCarousel} ref={this.rootRef}>
        {this.renderHeader()}
        {!loading && this.renderNotices()}
        {loading ? (
          this.renderSkeleton()
        ) : events.length === 0 ? (
          this.renderEmpty()
        ) : (
          <div className={styles.viewport}>
            {canScrollBack && (
              <button type="button" className={`${styles.navButton} ${styles.navPrev}`} onClick={() => this.scrollBy(-1)} aria-label="Previous events">
                <Icon iconName="ChevronLeft" />
              </button>
            )}
            <div className={styles.track} ref={this.trackRef} onScroll={this.updateScrollButtons} role="list">
              {events.map((item) => this.renderCard(item))}
            </div>
            {canScrollForward && (
              <button type="button" className={`${styles.navButton} ${styles.navNext}`} onClick={() => this.scrollBy(1)} aria-label="More events">
                <Icon iconName="ChevronRight" />
              </button>
            )}
          </div>
        )}
        {selected && <EventDialog event={selected} onClose={() => this.setState({ selected: null })} />}
      </div>
    );
  }
}
