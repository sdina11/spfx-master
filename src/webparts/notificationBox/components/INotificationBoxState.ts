import { ISPListNotificationItem } from "./INotification";

export interface INotificationBoxState {
  items: ISPListNotificationItem[];
  expanded: boolean;
  hasPermission: boolean;
  limitTo: number;
}
