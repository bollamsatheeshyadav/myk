import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IDisplayProps {
  context: WebPartContext;
  folderPath: string;
}