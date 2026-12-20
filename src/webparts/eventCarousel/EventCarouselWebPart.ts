import * as React from 'react';
import * as ReactDom from 'react-dom';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneField,
  PropertyPaneHorizontalRule,
  PropertyPaneLabel,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'EventCarouselWebPartStrings';
import EventCarousel from './components/EventCarousel';
import { IEventCarouselProps, IEventLoadSummary } from './components/IEventCarouselProps';
import PortalSetupComponent from '../../shared/PortalSetupComponent';
import {
  GRAPH_PERMISSION,
  IEventQuery,
  ISourceStatus,
  calendarsToLines,
  groupsToLines,
  invalidCalendarLines,
  invalidGroupLines,
  parseOutlookGroups,
  parseSharePointCalendars,
  siteGroupId
} from './services/eventSources';

export interface IEventCarouselWebPartProps {
  title: string;
  slidesCount: number;
  daysAhead: number;
  maxEvents: number;
  showAddEvent: boolean;
  allEvents: string;
  includeSiteEvents: boolean;
  /** One per line: site URL | list title or ID (optional) | label (optional). */
  extraCalendars: string;
  showOutlookEvents: boolean;
  includeSiteGroup: boolean;
  /** One per line: group ID | label (optional) | colour (optional). */
  outlookGroups: string;
  showPortalSetup: boolean;

  // Saved by earlier versions; migrated in onInit and then removed.
  listDetails?: any;
  calendarGroups?: any;
  eventStartDate?: string;
  eventEndDate?: string;
}

const DEFAULTS = {
  title: 'Upcoming events',
  slidesCount: 3,
  daysAhead: 90,
  maxEvents: 20
};

export default class EventCarouselWebPart extends BaseClientSideWebPart<IEventCarouselWebPartProps> {
  private _lastSummary: IEventLoadSummary | null = null;

  protected onInit(): Promise<void> {
    this._migrateLegacyProperties();
    return super.onInit();
  }

  /**
   * Older versions stored JSON in "listDetails" and "calendarGroups", seeded with placeholder sites and
   * groups from another tenant, and fixed start and end dates. Keep anything real, drop the placeholders.
   */
  private _migrateLegacyProperties(): void {
    const p = this.properties;
    if (p.extraCalendars === undefined) {
      p.extraCalendars = calendarsToLines(parseSharePointCalendars(p.listDetails));
    }
    if (p.outlookGroups === undefined) {
      const groups = parseOutlookGroups(p.calendarGroups);
      p.outlookGroups = groupsToLines(groups);
      if (p.showOutlookEvents === undefined) p.showOutlookEvents = groups.length > 0;
    }
    if (p.title === undefined) p.title = DEFAULTS.title;
    if (p.includeSiteEvents === undefined) p.includeSiteEvents = true;
    if (p.includeSiteGroup === undefined) p.includeSiteGroup = true;
    if (p.showOutlookEvents === undefined) p.showOutlookEvents = false;
    if (p.showAddEvent === undefined) p.showAddEvent = true;
    if (typeof p.showPortalSetup !== 'boolean') p.showPortalSetup = false;
    p.slidesCount = this._number(p.slidesCount, DEFAULTS.slidesCount, 1, 5);
    p.daysAhead = this._number(p.daysAhead, DEFAULTS.daysAhead, 7, 365);
    p.maxEvents = this._number(p.maxEvents, DEFAULTS.maxEvents, 5, 50);
    delete p.listDetails;
    delete p.calendarGroups;
    delete p.eventStartDate;
    delete p.eventEndDate;
  }

  private _number(value: any, fallback: number, min: number, max: number): number {
    const n = Number(value);
    return isFinite(n) && n > 0 ? Math.min(max, Math.max(min, Math.round(n))) : fallback;
  }

  private _query(): IEventQuery {
    const p = this.properties;
    return {
      includeSiteEvents: p.includeSiteEvents !== false,
      extraCalendars: parseSharePointCalendars(p.extraCalendars),
      showOutlookEvents: p.showOutlookEvents === true,
      includeSiteGroup: p.includeSiteGroup !== false,
      outlookGroups: parseOutlookGroups(p.outlookGroups),
      daysAhead: this._number(p.daysAhead, DEFAULTS.daysAhead, 7, 365),
      maxEvents: this._number(p.maxEvents, DEFAULTS.maxEvents, 5, 50)
    };
  }

  public render(): void {
    if (this.properties.showPortalSetup === true) {
      this._renderLicensed(React.createElement(PortalSetupComponent, { context: this.context }));
      return;
    }

    const query = this._query();
    const element: React.ReactElement<IEventCarouselProps> = React.createElement(EventCarousel, {
      context: this.context,
      title: (this.properties.title || '').trim(),
      slidesCount: this._number(this.properties.slidesCount, DEFAULTS.slidesCount, 1, 5),
      query,
      queryKey: JSON.stringify(query),
      allEventsUrl: (this.properties.allEvents || '').trim(),
      showAddEvent: this.properties.showAddEvent !== false,
      isEditMode: this.displayMode === DisplayMode.Edit,
      onLoaded: this._onLoaded
    });

    this._renderLicensed(element);
  }

  private _renderLicensed(element: React.ReactElement): void {
    ReactDom.render(
      element,
      this.domElement
    );
  }

  private _onLoaded = (summary: IEventLoadSummary): void => {
    this._lastSummary = summary;
    if (this.context.propertyPane.isPropertyPaneOpen()) {
      this.context.propertyPane.refresh();
    }
  };

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (propertyPath === 'showOutlookEvents' || propertyPath === 'includeSiteEvents') {
      this._lastSummary = null; // old status lines no longer apply
      this.context.propertyPane.refresh();
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('2.0');
  }

  // ---------------------------------------------------------------------------
  // Property pane
  // ---------------------------------------------------------------------------

  private _statusFields(kind: 'SharePoint' | 'Outlook'): IPropertyPaneField<any>[] {
    if (!this._lastSummary) return [];
    const statuses = this._lastSummary.statuses.filter((s) => s.kind === kind);
    if (statuses.length === 0) return [];
    const line = (s: ISourceStatus): string => {
      if (!s.ok) return `✕ ${s.name}: ${s.message || strings.StatusFailed}`;
      if (s.message) return `• ${s.name}: ${s.message}`;
      return `✓ ${s.name}: ${s.count === 1 ? strings.StatusOneEvent : strings.StatusEvents.replace('{0}', String(s.count))}`;
    };
    return [
      PropertyPaneLabel(`${kind}StatusHeading`, { text: strings.StatusHeading }),
      ...statuses.map((s, i) => PropertyPaneLabel(`${kind}Status${i}`, { text: line(s) }))
    ];
  }

  private _validateCalendars = (value: string): string => {
    const bad = invalidCalendarLines(value || '');
    return bad.length ? strings.InvalidCalendarLines.replace('{0}', bad.join('; ')) : '';
  };

  private _validateGroups = (value: string): string => {
    const bad = invalidGroupLines(value || '');
    return bad.length ? strings.InvalidGroupLines.replace('{0}', bad.join('; ')) : '';
  };

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const p = this.properties;
    const outlookOn = p.showOutlookEvents === true;
    const hasSiteGroup = !!siteGroupId(this.context);

    const outlookFields: IPropertyPaneField<any>[] = [
      PropertyPaneToggle('showOutlookEvents', {
        label: strings.ShowOutlookLabel,
        onText: strings.On,
        offText: strings.Off
      })
    ];
    if (outlookOn) {
      outlookFields.push(
        PropertyPaneToggle('includeSiteGroup', {
          label: hasSiteGroup ? strings.IncludeSiteGroupLabel : strings.IncludeSiteGroupUnavailable,
          onText: strings.On,
          offText: strings.Off,
          disabled: !hasSiteGroup
        }),
        PropertyPaneTextField('outlookGroups', {
          label: strings.OutlookGroupsLabel,
          description: strings.OutlookGroupsDescription,
          placeholder: '00000000-0000-0000-0000-000000000000 | Training | #7A3FD8',
          multiline: true,
          rows: 4,
          resizable: true,
          onGetErrorMessage: this._validateGroups,
          deferredValidationTime: 600
        }),
        PropertyPaneLabel('graphPermission', { text: strings.GraphPermissionNote.replace('{0}', GRAPH_PERMISSION) }),
        ...this._statusFields('Outlook')
      );
    } else {
      outlookFields.push(PropertyPaneLabel('outlookOff', { text: strings.OutlookOffNote }));
    }

    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          displayGroupsAsAccordion: true,
          groups: [
            {
              groupName: strings.DisplayGroupName,
              groupFields: [
                PropertyPaneTextField('title', {
                  label: strings.TitleLabel,
                  placeholder: DEFAULTS.title,
                  description: strings.TitleDescription
                }),
                PropertyPaneSlider('slidesCount', {
                  label: strings.SlidesCountLabel,
                  min: 1,
                  max: 5,
                  step: 1,
                  showValue: true
                }),
                PropertyPaneSlider('daysAhead', {
                  label: strings.DaysAheadLabel,
                  min: 7,
                  max: 365,
                  step: 1,
                  showValue: true
                }),
                PropertyPaneSlider('maxEvents', {
                  label: strings.MaxEventsLabel,
                  min: 5,
                  max: 50,
                  step: 5,
                  showValue: true
                }),
                PropertyPaneHorizontalRule(),
                PropertyPaneToggle('showAddEvent', {
                  label: strings.ShowAddEventLabel,
                  onText: strings.On,
                  offText: strings.Off
                }),
                PropertyPaneTextField('allEvents', {
                  label: strings.AllEventsLabel,
                  description: strings.AllEventsDescription,
                  placeholder: 'https://'
                })
              ]
            },
            {
              groupName: strings.SharePointGroupName,
              groupFields: [
                PropertyPaneToggle('includeSiteEvents', {
                  label: strings.IncludeSiteEventsLabel,
                  onText: strings.On,
                  offText: strings.Off
                }),
                PropertyPaneTextField('extraCalendars', {
                  label: strings.ExtraCalendarsLabel,
                  description: strings.ExtraCalendarsDescription,
                  placeholder: 'https://contoso.sharepoint.com/sites/hr | Events | HR',
                  multiline: true,
                  rows: 4,
                  resizable: true,
                  onGetErrorMessage: this._validateCalendars,
                  deferredValidationTime: 600
                }),
                ...this._statusFields('SharePoint')
              ]
            },
            {
              groupName: strings.OutlookGroupName,
              isCollapsed: !outlookOn,
              groupFields: outlookFields
            },
            {
              groupName: strings.AdvancedGroupName,
              isCollapsed: true,
              groupFields: [
                PropertyPaneToggle('showPortalSetup', {
                  label: strings.ShowPortalSetupLabel,
                  onText: strings.PortalSetupOn,
                  offText: strings.PortalSetupOff
                })
              ]
            },
          ]
        }
      ]
    };
  }
}
