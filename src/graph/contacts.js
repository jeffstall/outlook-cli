/**
 * Search contacts (personal contacts + People/GAL).
 * Uses both /contacts and /people for comprehensive results.
 */
export async function searchContacts(client, query, options = {}) {
  const top = options.top || 25;
  const results = [];

  // Search personal contacts
  try {
    const contactsPath = `${client.userPath}/contacts?$filter=startswith(displayName,'${encodeURIComponent(query)}') or startswith(givenName,'${encodeURIComponent(query)}') or startswith(surname,'${encodeURIComponent(query)}')&$top=${top}&$select=id,displayName,emailAddresses,companyName,jobTitle,mobilePhone,businessPhones`;
    const contactsResponse = await client.get(contactsPath);
    if (contactsResponse.value) {
      results.push(...contactsResponse.value.map(c => ({ ...c, source: 'contacts' })));
    }
  } catch {
    // Personal contacts search may fail for some account types; continue
  }

  // Search People (GAL + relevance-ranked)
  try {
    const peoplePath = `${client.userPath}/people?$search="${encodeURIComponent(query)}"&$top=${top}&$select=id,displayName,emailAddresses,companyName,jobTitle,department`;
    const peopleResponse = await client.get(peoplePath);
    if (peopleResponse.value) {
      results.push(...peopleResponse.value.map(p => ({ ...p, source: 'people' })));
    }
  } catch {
    // People API may not be available for personal accounts; continue
  }

  // Deduplicate by email address
  const seen = new Set();
  return results.filter(r => {
    const email = r.emailAddresses?.[0]?.address;
    if (!email || seen.has(email.toLowerCase())) return false;
    seen.add(email.toLowerCase());
    return true;
  });
}
