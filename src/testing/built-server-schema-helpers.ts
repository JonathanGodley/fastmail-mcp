// Schema reading shared by the built-server-*.test.ts files that check an advertised array
// parameter. Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

// The element constraint sits in `items`, which applies to array instances only, so it
// reads the same off a type union (property-level `items`) as off the array branch of a
// `oneOf`.
export function arrayItems(declared: any): any {
  if (declared.items) return declared.items;
  const branch = (declared.oneOf ?? declared.anyOf ?? []).find((b: any) => b.type === 'array');
  return branch?.items;
}
