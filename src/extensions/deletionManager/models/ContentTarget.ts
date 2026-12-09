export type ContentType = 'File' | 'Folder' | 'ListItem';

export interface ContentTarget {
  contentType: ContentType;
  siteUrl: string;
  webId: string;
  listId: string;
  itemId: number;
  uniqueId?: string;
  name: string;
  serverRelativeUrl?: string;
  parentFolderUrl?: string;
  listTitle?: string;
  fileExtension?: string;
  modified?: string;
}
