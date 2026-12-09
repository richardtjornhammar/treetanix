export type WorkItem = {
  seq: string; parent: string; title: string; description: string; priority: string;
  status: string; area: string; owner: string; deputyOwners: string; tags: string; comment: string;
  relatedSeq: string; startDate: string; endDate: string; color: string;
  fields: Record<string, string>;
};
export type Update = { seq:string; date:string; type:string; information:string; author:string; id:string };
export type Person = { name:string; area:string; email:string };
export type WorkbookData = { items:WorkItem[]; updates:Update[]; people:Person[]; headers:string[]; extraHeaders:string[]; projectName?:string };
