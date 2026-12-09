import { getFileExtension, getParentFolderUrl } from './pathUtils';

describe('getParentFolderUrl', () => {
  it('returns the parent of a nested file path', () => {
    expect(getParentFolderUrl('/sites/s/Shared Documents/Finance/2025/Reports/Report-A.pdf')).toEqual(
      '/sites/s/Shared Documents/Finance/2025/Reports'
    );
  });

  it('returns root for a top-level item', () => {
    expect(getParentFolderUrl('/Report-A.pdf')).toEqual('/');
  });

  it('ignores a trailing slash on a folder path', () => {
    expect(getParentFolderUrl('/sites/s/Shared Documents/Finance/')).toEqual('/sites/s/Shared Documents');
  });
});

describe('getFileExtension', () => {
  it('returns the lowercased extension', () => {
    expect(getFileExtension('Report-A.PDF')).toEqual('pdf');
  });

  it('returns undefined for a name with no extension', () => {
    expect(getFileExtension('Finance')).toBeUndefined();
  });

  it('returns undefined for a dotfile with nothing after the dot', () => {
    expect(getFileExtension('file.')).toBeUndefined();
  });
});
