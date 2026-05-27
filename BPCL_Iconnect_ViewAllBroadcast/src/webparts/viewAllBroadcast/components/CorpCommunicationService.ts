/* eslint-disable @typescript-eslint/no-explicit-any */
import { SPFI } from "@pnp/sp";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IAttachmentFile {
  FileName: string;
  ServerRelativeUrl: string;
}

export interface INewsCard {
  id: number;
  title: string;
  description: string;
  date: string;
  created: Date;
  img: string;
  likes: number;
  attachments: IAttachmentFile[];
  publishedDate?: string;
  eventDate?: string;
  broadcastType?: string;
   publishIn?: string;
}

export default class CorpCommunicationService {

 constructor(private sp: SPFI, private context: WebPartContext) {}

private async getUserGroups(): Promise<Set<string>> {

  const client = await this.context.msGraphClientFactory.getClient("3");

  let requestUrl = "/me/transitiveMemberOf?$select=displayName";
  const userGroups = new Set<string>();

  while (requestUrl) {

    const response = await client.api(requestUrl).get();

    if (response.value) {
      response.value.forEach((g: any) => {
        if (g.displayName) {
          userGroups.add(g.displayName);
        }
      });
    }
    requestUrl = response["@odata.nextLink"]
      ? response["@odata.nextLink"].replace("https://graph.microsoft.com/v1.0", "")
      : null;
  }

  return userGroups;
}
  
private async getTaxonomyLabels(): Promise<Map<number, string>> {

    const items = await this.sp.web.lists
      .getByTitle("TaxonomyHiddenList")
      .items
      .select("Id", "Term")
      .top(5000)();

    const map = new Map<number, string>();

    items.forEach(item => {
      map.set(item.Id, item.Term);
    });

    return map;
}

 
  // ===============================
  // Get Top 8 Broadcast
  // ===============================

public async getTopBroadcast(): Promise<INewsCard[]> {

    const taxonomyMap = await this.getTaxonomyLabels();
     const userGroups = await this.getUserGroups();

    const items: any[] = await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items
      .select(
        "Id",
        "Title",
        "MainDescription",
        "Created",
        "PublishedDate",
        "EventDate",
        "PublishIn",
        "AttachmentFiles",
        "BroadcastType/WssId",
        "DLGroup/Title"
      )
      .expand("AttachmentFiles","DLGroup")
      .filter("Created ge datetime'2024-12-31T00:00:00Z' and CommunicationType eq 'Broadcast' and Status eq 'Published'")
      .orderBy("Created", false)
      .top(100)();

       // DL Filtering using userGroups
        
        const filteredItems: any[] = [];

        for (const item of items) {

            if (filteredItems.length === 8) break;

            if (!item.DLGroup || item.DLGroup.length === 0) {
                filteredItems.push(item);
                continue;
            }

            let hasAccess = false;

            for (const dl of item.DLGroup) {

                if (!dl.Title) continue;

                if (userGroups.has(dl.Title)) {
                    hasAccess = true;
                    break;
                }
            }

            if (hasAccess) {
                filteredItems.push(item);
            }
        }
 return filteredItems.map(item => this.mapItem(item, taxonomyMap));

}

  // ===============================
  // Get All Broadcast (Pagination)
  // ===============================
 
public async getAllBroadcast(
  page: number,
  pageSize: number,
  lastId?: number
): Promise<{ items: INewsCard[]; lastId?: number }> {

  const taxonomyMap = await this.getTaxonomyLabels();
  const userGroups = await this.getUserGroups();

  const filteredItems: any[] = [];
  let currentLastId = lastId;
  let items: any[] = [];

  while (filteredItems.length < pageSize) {

    let filterQuery =
      "Created ge datetime'2024-12-31T00:00:00Z' and CommunicationType eq 'Broadcast' and Status eq 'Published'";

    if (currentLastId) {
      filterQuery += ` and Id lt ${currentLastId}`;
    }

    items = await this.sp.web.lists
      .getByTitle("CorpCommunication")
      .items
      .select(
        "Id",
        "Title",
        "MainDescription",
        "Created",
        "PublishedDate",
        "EventDate",
        "PublishIn",
        "AttachmentFiles",
        "BroadcastType/WssId",
        "DLGroup/Title"
      )
      .expand("AttachmentFiles","DLGroup")
      .filter(filterQuery)
      .orderBy("Created", false)
      .top(pageSize * 5)();   // small batch fetch

    if (!items.length) break;

    for (const item of items) {

      if (filteredItems.length === pageSize) break;

      if (!item.DLGroup || item.DLGroup.length === 0) {
        filteredItems.push(item);
        continue;
      }

      let hasAccess = false;

      for (const dl of item.DLGroup) {

        if (!dl.Title) continue;

        if (userGroups.has(dl.Title)) {
          hasAccess = true;
          break;
        }
      }

      if (hasAccess) {
        filteredItems.push(item);
      }
    }

    currentLastId = items[items.length - 1].Id;

    if (items.length < pageSize * 5) break;
  }

  const mapped = filteredItems.map((item: any) =>
    this.mapItem(item, taxonomyMap)
  );

  return { items: mapped, lastId: currentLastId };
}

  // ===============================
  // 🔥 Private Mapper for all 
  // ===============================

private mapItem(item: any, taxonomyMap: Map<number, string>): INewsCard {
     let imageUrl = "";

    if (item.AttachmentFiles?.length) {
      imageUrl = item.AttachmentFiles[0].ServerRelativeUrl;
    }
      let broadcastLabel = "";

      if (item.BroadcastType?.WssId) {

        const termLabel = taxonomyMap.get(item.BroadcastType.WssId);

        if (termLabel) {
          broadcastLabel =termLabel;
        }
      }
    // console.log("Final Broadcast Label:", broadcastLabel);

    return {
      id: item.Id,
      title: item.Title,
      description: item.MainDescription || "",
      created: new Date(item.Created),
      date: new Date(item.Created).toLocaleDateString("en-GB", {
        day: "2-digit",
        month: "short",
        year: "numeric"
      }),
      img: imageUrl || "https://via.placeholder.com/400x250?text=No+Image",
      likes: 0,
      attachments: item.AttachmentFiles || [],
      publishedDate: item.PublishedDate,
      eventDate: item.EventDate,
      broadcastType: broadcastLabel || "",
      publishIn: item.PublishIn || "" 
    };
    
}

public async getBroadcastIcons(): Promise<{ [key: string]: string }> {

  const taxonomyMap = await this.getTaxonomyLabels();

  const items: any[] = await this.sp.web.lists
    .getByTitle("BroadCastIcons")
    .items
    .select("FileRef", "BroadcastType/WssId")
    ();

  const iconMap: { [key: string]: string } = {};

  items.forEach(item => {

    if (item.BroadcastType?.WssId) {

      const termLabel = taxonomyMap.get(item.BroadcastType.WssId);

      if (termLabel) {
        const parentLabel = termLabel;

        iconMap[parentLabel.trim().toLowerCase()] = item.FileRef;
      }
    }

  });

  return iconMap;
}

public async searchBroadcast(
  year: number,
  month?: string,
  day?: number,
  dateType?: "publish" | "news",
  orgType: "DL" | "SBU" | "All" = "All",
  pageNumber: number = 1,
  pageSize: number = 500
): Promise<{ items: INewsCard[]; lastId?: number }> {

  const taxonomyMap = await this.getTaxonomyLabels();
  const userGroups = await this.getUserGroups();

  const filters: string[] = [];

  // Base filters
  filters.push("Created ge datetime'2024-12-31T00:00:00Z'");
  filters.push("CommunicationType eq 'Broadcast'");
  filters.push("Status eq 'Published'");

  // Date column
  const dateColumn = dateType === "publish" ? "PublishedDate" : "EventDate";

  if (!month) {
    const yearStart = new Date(year, 0, 1).toISOString();
    const yearEnd = new Date(year + 1, 0, 1).toISOString();
    filters.push(`${dateColumn} ge datetime'${yearStart}' and ${dateColumn} lt datetime'${yearEnd}'`);
  } else {
    const monthIndex = ["January","February","March","April","May","June","July","August","September","October","November","December"].indexOf(month);

    if (!day) {
      const monthStart = new Date(year, monthIndex, 1).toISOString();
      const monthEnd = new Date(year, monthIndex + 1, 1).toISOString();
      filters.push(`${dateColumn} ge datetime'${monthStart}' and ${dateColumn} lt datetime'${monthEnd}'`);
    } else {
      const dayStart = new Date(year, monthIndex, day, 0, 0, 0).toISOString();
      const dayEnd = new Date(year, monthIndex, day + 1, 0, 0, 0).toISOString();
      filters.push(`${dateColumn} ge datetime'${dayStart}' and ${dateColumn} lt datetime'${dayEnd}'`);
    }
  }

  const finalFilter = filters.join(" and ");

const filteredItems: any[] = [];
let currentLastId: number | undefined = undefined;
let items: any[] = [];

while (filteredItems.length < pageSize) {

  let filterQuery = finalFilter;

  if (currentLastId) {
    filterQuery += ` and Id lt ${currentLastId}`;
  }

  items = await this.sp.web.lists
    .getByTitle("CorpCommunication")
    .items
    .select(
      "Id",
      "Title",
      "MainDescription",
      "Created",
      "PublishedDate",
      "EventDate",
      "PublishIn",
      "AttachmentFiles",
      "BroadcastType/WssId",
      "DLGroup/Title"
    )
    .expand("AttachmentFiles","DLGroup")
    .filter(filterQuery)
    .orderBy("Created", false)
    .top(pageSize * 5)();

  if (!items.length) break;

  for (const item of items) {

    if (filteredItems.length === pageSize) break;

    if (!item.DLGroup || item.DLGroup.length === 0) {
      filteredItems.push(item);
      continue;
    }

    let hasAccess = false;

    for (const dl of item.DLGroup) {

      if (!dl.Title) continue;

      if (userGroups.has(dl.Title)) {
        hasAccess = true;
        break;
      }
    }

    if (hasAccess) {
      filteredItems.push(item);
    }
  }

  currentLastId = items[items.length - 1].Id;

  if (items.length < pageSize * 5) break;
}

const mapped = filteredItems.map(item => this.mapItem(item, taxonomyMap));

return { items: mapped, lastId: currentLastId };
}


}
