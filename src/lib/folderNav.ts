export type FolderCrumb = { id: string; name: string; driveId: string };

export function pushCrumb(crumbs: FolderCrumb[], next: FolderCrumb): FolderCrumb[] {
  return [...crumbs, next];
}

export function upCrumb(crumbs: FolderCrumb[]): FolderCrumb[] {
  return crumbs.length > 1 ? crumbs.slice(0, -1) : crumbs;
}

export function crumbPath(crumbs: FolderCrumb[]): string {
  return crumbs.map((crumb) => crumb.name).join(" / ");
}

export function jumpCrumb(crumbs: FolderCrumb[], index: number): FolderCrumb[] {
  if (index < 0 || index >= crumbs.length) return crumbs;
  return crumbs.slice(0, index + 1);
}

export function isDarkBackground(color: string | undefined): boolean {
  const hex = (color || "").replace("#", "");
  if (hex.length !== 6) return false;
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  return (r * 299 + g * 587 + b * 114) / 1000 < 140;
}

export function sideBySideUrl(webUrl: string, desktop: boolean): string {
  if (!webUrl) return "";
  return desktop ? `ms-word:ofe|u|${webUrl}` : webUrl;
}
