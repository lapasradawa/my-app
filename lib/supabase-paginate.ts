// Supabase/PostgREST caps an unranged select at 1000 rows by default. Any
// query expected to return more than that silently drops the rest instead
// of erroring — this has already caused real bugs against po_items (2800+
// rows and growing): a newly-uploaded project missing from a picker, and a
// whole project's Cost Compare table quietly missing items that hadn't
// been re-quoted recently. Pass a function that applies .range(from, to)
// to your query (plus a deterministic order, e.g. "id", so page boundaries
// never repeat or skip a row) and this loops until a page comes back short.
export async function fetchAllRows<T>(
  pageFn: (from: number, to: number) => PromiseLike<{ data: T[] | null; error: unknown }>
): Promise<T[]> {
  const pageSize = 1000
  const all: T[] = []
  for (let from = 0; ; from += pageSize) {
    const { data, error } = await pageFn(from, from + pageSize - 1)
    if (error || !data) break
    all.push(...data)
    if (data.length < pageSize) break
  }
  return all
}
