import { IList, RowAccessor } from '@microsoft/sp-listview-extensibility';
import { ContentTarget } from '../models/ContentTarget';
import { getFileExtension, getParentFolderUrl } from './pathUtils';

export interface IPageContextInfo {
  siteUrl: string;
  webId: string;
}

/**
 * Builds a ContentTarget from the single selected ListView row. FSObjType (0 = item/file,
 * 1 = folder) is only present on lists/libraries that support folders; its absence means
 * an ordinary list item.
 * ponytail: FSObjType/FileRef heuristic for File vs ListItem, revisit if a list type surfaces
 * that breaks it (e.g. a list with folders but no files).
 */
export function buildContentTarget(row: RowAccessor, list: IList, pageContext: IPageContextInfo): ContentTarget {
  const fsObjType = row.getValueByName('FSObjType');
  const fileRef = row.getValueByName('FileRef') as string | undefined;
  const isFolder = fsObjType === '1' || fsObjType === 1;
  const isFile = !isFolder && !!fileRef && !!row.getValueByName('File_x0020_Type');

  // Plain list items (not a real file/folder) still have a FileLeafRef/FileRef under the hood -
  // SharePoint auto-generates a synthetic one like "4_.000" for internal storage/versioning - so
  // it must NOT be preferred as the display name here, only for actual files/folders.
  const name: string = isFile || isFolder
    ? row.getValueByName('FileLeafRef') || row.getValueByName('Title') || '(untitled)'
    : row.getValueByName('Title') || row.getValueByName('FileLeafRef') || '(untitled)';
  const itemId = Number(row.getValueByName('ID'));

  return {
    contentType: isFolder ? 'Folder' : isFile ? 'File' : 'ListItem',
    siteUrl: pageContext.siteUrl,
    webId: pageContext.webId,
    listId: list.guid.toString(),
    itemId,
    uniqueId: row.getValueByName('UniqueId') || row.getValueByName('GUID') || undefined,
    name,
    serverRelativeUrl: fileRef,
    parentFolderUrl: fileRef ? getParentFolderUrl(fileRef) : undefined,
    listTitle: list.title,
    fileExtension: isFile ? getFileExtension(name) : undefined,
    modified: row.getValueByName('Modified') || undefined
  };
}
