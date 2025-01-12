import { ISPListNotificationItem } from "./INotification";

export class NotificationClass {
    public Title   :string;
    public Content :string;
    public Date    :string;
    public Enabled : boolean;
    public GUID: string;
    public isSelected: boolean = false;
    public isShowReadMore: boolean;
    
    constructor(item: ISPListNotificationItem) {
      this.Title = item.Title;
      this.Content = item.Content;
      this.Date = item.Date;
      this.Enabled = item.Enabled;
      this.GUID = item.GUID;
      this.isSelected = item.isSelected;
      this.isShowReadMore = item.isShowReadMore;
  }
}