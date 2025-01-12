import { ServiceScope } from "@microsoft/sp-core-library";

export interface IHeaderProps {
  description: string;
  serviceScope: ServiceScope;
}
