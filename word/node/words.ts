// The texts that the converter says of a file, out of all those of the app: in what is published there are no others.
export function wordsOfFiles(all: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(all).filter(([key]) => /^(?:import|export|mark|read|table-style|theme-color|gap|gap-state|gap-says)\.|^open\.(?:has-code|too-deep|docx-too-big|docx-broken|old-doc|not-a-document|too-big)$/.test(key)));
}
