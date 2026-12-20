declare interface IEventCarouselWebPartStrings {
  PropertyPaneDescription: string;
  DisplayGroupName: string;
  TitleLabel: string;
  TitleDescription: string;
  SlidesCountLabel: string;
  DaysAheadLabel: string;
  MaxEventsLabel: string;
  ShowAddEventLabel: string;
  AllEventsLabel: string;
  AllEventsDescription: string;
  SharePointGroupName: string;
  IncludeSiteEventsLabel: string;
  ExtraCalendarsLabel: string;
  ExtraCalendarsDescription: string;
  InvalidCalendarLines: string;
  OutlookGroupName: string;
  ShowOutlookLabel: string;
  IncludeSiteGroupLabel: string;
  IncludeSiteGroupUnavailable: string;
  OutlookGroupsLabel: string;
  OutlookGroupsDescription: string;
  InvalidGroupLines: string;
  GraphPermissionNote: string;
  OutlookOffNote: string;
  AdvancedGroupName: string;
  ShowPortalSetupLabel: string;
  PortalSetupOn: string;
  PortalSetupOff: string;
  StatusHeading: string;
  StatusEvents: string;
  StatusOneEvent: string;
  StatusFailed: string;
  On: string;
  Off: string;
}

declare module 'EventCarouselWebPartStrings' {
  const strings: IEventCarouselWebPartStrings;
  export = strings;
}
