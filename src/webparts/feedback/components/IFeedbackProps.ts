import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IFeedbackProps {
  description: string;
  context: WebPartContext;
  siteUrl: string
}
