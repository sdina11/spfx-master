import { ISPListNotificationItem } from "./IReports";

export class NotificationClass {
  public Title: string;
  public Content: string;
  public Date: string;
  public GUID: string;

  constructor(item: ISPListNotificationItem) {
    this.Title = item.Title;
    this.Content = item.Content;
    this.Date = item.Date;
    this.GUID = item.GUID;
  }
}