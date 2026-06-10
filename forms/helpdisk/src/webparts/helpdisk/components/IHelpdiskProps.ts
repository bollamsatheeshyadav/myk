import { SPFI } from "@pnp/sp";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IHelpdiskProps {
  description: string;
  sp: SPFI;
  context: WebPartContext;
}