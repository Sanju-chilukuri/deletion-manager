export function getParentFolderUrl(serverRelativeUrl: string): string {
  const trimmed = serverRelativeUrl.replace(/\/+$/, '');
  const lastSlash = trimmed.lastIndexOf('/');
  return lastSlash <= 0 ? '/' : trimmed.substring(0, lastSlash);
}

export function getFileExtension(name: string): string | undefined {
  const lastDot = name.lastIndexOf('.');
  return lastDot > 0 && lastDot < name.length - 1 ? name.substring(lastDot + 1).toLowerCase() : undefined;
}
