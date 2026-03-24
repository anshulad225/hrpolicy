import { getGraphClient } from './graphClient';
import type { GraphDriveItem } from '@/types/policy';

const SHAREPOINT_SITE_ID = process.env.SHAREPOINT_SITE_ID!;
const SHAREPOINT_DRIVE_ID = process.env.SHAREPOINT_DRIVE_ID!;
const SHAREPOINT_FOLDER_ID = process.env.SHAREPOINT_FOLDER_ID!;

export async function listPoliciesFromSharePoint(): Promise<GraphDriveItem[]> {
  const client = await getGraphClient();

  const response = await client
    .api(
      `/sites/${SHAREPOINT_SITE_ID}/drives/${SHAREPOINT_DRIVE_ID}/items/${SHAREPOINT_FOLDER_ID}/children`
    )
    .select('id,name,file,size,lastModifiedDateTime,eTag,webUrl')
    .filter('file ne null')
    .get();

  return (response.value ?? []) as GraphDriveItem[];
}

export async function getFileDownloadUrl(itemId: string): Promise<string> {
  const client = await getGraphClient();

  const item = await client
    .api(
      `/sites/${SHAREPOINT_SITE_ID}/drives/${SHAREPOINT_DRIVE_ID}/items/${itemId}`
    )
    .select('id,name,file,@microsoft.graph.downloadUrl')
    .get();

  const downloadUrl = item['@microsoft.graph.downloadUrl'];

  if (!downloadUrl) {
    throw new Error(`No download URL returned for item ${itemId}`);
  }

  return downloadUrl as string;
}

export async function getFileMimeType(itemId: string): Promise<string> {
  const client = await getGraphClient();

  const item = await client
    .api(
      `/sites/${SHAREPOINT_SITE_ID}/drives/${SHAREPOINT_DRIVE_ID}/items/${itemId}`
    )
    .select('file')
    .get();

  return (item.file?.mimeType as string) ?? 'application/octet-stream';
}
