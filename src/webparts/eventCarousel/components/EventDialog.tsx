import * as React from "react";
import DOMPurify from "dompurify";
import { Modal } from "office-ui-fabric-react/lib/Modal";
import { Icon } from "office-ui-fabric-react/lib/Icon";
import styles from "./EventCarousel.module.scss";
import { ICarouselEvent, downloadIcs } from "../services/eventSources";
import { shade, whenLong } from "./eventFormat";

interface IEventDialogProps {
  event: ICarouselEvent;
  onClose: () => void;
}

const EventDialog: React.FC<IEventDialogProps> = ({ event, onClose }) => {
  const description = React.useMemo(
    () => DOMPurify.sanitize(event.description || "", { FORBID_TAGS: ["style", "script", "form", "input", "button", "iframe"], ADD_ATTR: ["target"] }),
    [event.description]
  );
  const hasDescription = description.replace(/<[^>]*>|&nbsp;|\s/g, "").length > 0;

  return (
    <Modal isOpen onDismiss={onClose} isBlocking={false} containerClassName={styles.dialog} titleAriaId="event-dialog-title">
      <div className={styles.dialogBanner} style={{ background: `linear-gradient(135deg, ${event.color}, ${shade(event.color)})` }}>
        {event.bannerUrl && <img className={styles.mediaImage} src={event.bannerUrl} alt="" onError={(e) => ((e.target as HTMLImageElement).style.display = "none")} />}
        <button type="button" className={styles.dialogClose} onClick={onClose} aria-label="Close">
          <Icon iconName="Cancel" />
        </button>
      </div>
      <div className={styles.dialogBody}>
        <h2 id="event-dialog-title" className={styles.dialogTitle}>{event.title}</h2>
        <div className={styles.dialogRow}>
          <Icon iconName="Clock" className={styles.metaIcon} />
          <span>{whenLong(event)}</span>
        </div>
        {event.location && (
          <div className={styles.dialogRow}>
            <Icon iconName="POI" className={styles.metaIcon} />
            <span>{event.location}</span>
          </div>
        )}
        {event.organizerName && (
          <div className={styles.dialogRow}>
            <Icon iconName="Contact" className={styles.metaIcon} />
            <span>Organised by {event.organizerName}</span>
          </div>
        )}
        <div className={styles.dialogRow}>
          <span className={styles.sourceDot} style={{ background: event.color }} />
          <span>
            {event.sourceKind === "Outlook" ? "Outlook group calendar: " : "SharePoint: "}
            {event.sourceUrl ? <a href={event.sourceUrl} target="_blank" rel="noopener noreferrer">{event.sourceName}</a> : event.sourceName}
          </span>
        </div>
        {event.category && (
          <div className={styles.dialogRow}>
            <Icon iconName="Tag" className={styles.metaIcon} />
            <span>{event.category}</span>
          </div>
        )}
        {hasDescription && <div className={styles.dialogDescription} dangerouslySetInnerHTML={{ __html: description }} />}
      </div>
      <div className={styles.dialogFooter}>
        <button type="button" className={styles.secondaryButton} onClick={() => downloadIcs(event)}>
          <Icon iconName="AddEvent" /> Add to my calendar
        </button>
        {event.openUrl && (
          <a className={styles.primaryButton} href={event.openUrl} target="_blank" rel="noopener noreferrer">
            Open event <Icon iconName="OpenInNewWindow" />
          </a>
        )}
      </div>
    </Modal>
  );
};

export default EventDialog;
