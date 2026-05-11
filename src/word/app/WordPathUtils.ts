export function parseWordPath(rawPath: string | undefined): number[] | null {
  if (!rawPath) {
    return null;
  }

  const segments = rawPath.split('.').map((segment) => Number(segment));
  if (segments.some((segment) => Number.isNaN(segment) || segment < 0)) {
    return null;
  }

  return segments;
}
