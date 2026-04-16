/**
 * Contact search — Graph API wrappers.
 *
 * DUAL-SOURCE STRATEGY: We search two separate Graph APIs and merge results:
 *   1. /contacts — the user's personal contacts (Outlook address book).
 *      Uses $filter with startswith() because /contacts doesn't support $search.
 *   2. /people — relevance-ranked results from the Global Address List (GAL)
 *      and recent communication history. Uses $search (KQL).
 *
 * Why both? Personal contacts give the user's curated address book; People API
 * gives the full org directory plus ML-ranked relevance. Neither alone is sufficient.
 *
 * IMPORTANT: The People API (/people) requires the People.Read scope, which is
 * only available for work/school (Azure AD) accounts. Personal Microsoft accounts
 * will get a 403 here — we catch and continue so the command still returns
 * personal contacts.
 *
 * Results are tagged with a `source` field ("contacts" or "people") so the UI
 * can show where each result came from.
 */

/**
 * Search contacts across personal contacts and the People API (GAL).
 *
 * Order of operations:
 *   1. Query /contacts with $filter (personal address book)
 *   2. Query /people with $search (org directory + relevance)
 *   3. Merge and deduplicate by primary email address (case-insensitive)
 *
 * @param {object} client - Graph client with userPath
 * @param {string} query - Search string (name prefix or keyword)
 * @param {object} options - { top: number }
 * @returns {Array} Deduplicated contacts with `source` field
 */
export async function searchContacts(client, query, options = {}) {
  const top = options.top || 25;
  const results = [];

  // Source 1: Personal contacts — $filter with startswith on name fields
  // Graph endpoint: GET {userPath}/contacts?$filter=startswith(...)
  try {
    const contactsPath = `${client.userPath}/contacts?$filter=startswith(displayName,'${encodeURIComponent(query)}') or startswith(givenName,'${encodeURIComponent(query)}') or startswith(surname,'${encodeURIComponent(query)}')&$top=${top}&$select=id,displayName,emailAddresses,companyName,jobTitle,mobilePhone,businessPhones`;
    const contactsResponse = await client.get(contactsPath);
    if (contactsResponse.value) {
      results.push(...contactsResponse.value.map(c => ({ ...c, source: 'contacts' })));
    }
  } catch {
    // Personal contacts search may fail for some account types; continue
  }

  // Source 2: People API — relevance-ranked from GAL + communication history
  // Graph endpoint: GET {userPath}/people?$search="..."
  try {
    const peoplePath = `${client.userPath}/people?$search="${encodeURIComponent(query)}"&$top=${top}&$select=id,displayName,emailAddresses,companyName,jobTitle,department`;
    const peopleResponse = await client.get(peoplePath);
    if (peopleResponse.value) {
      results.push(...peopleResponse.value.map(p => ({ ...p, source: 'people' })));
    }
  } catch {
    // People API requires People.Read scope — unavailable for personal accounts
  }

  // Deduplicate by primary email address (case-insensitive).
  // Personal contacts are added first, so they win on duplicates — the user's
  // own contact data takes precedence over GAL entries.
  const seen = new Set();
  return results.filter(r => {
    const email = r.emailAddresses?.[0]?.address;
    if (!email || seen.has(email.toLowerCase())) return false;
    seen.add(email.toLowerCase());
    return true;
  });
}
