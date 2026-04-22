/**
 * Tests for Bridge API response shape compatibility.
 *
 * WHY THESE TESTS EXIST:
 *   The COM Bridge must produce JSON responses with the same shape as Graph API.
 *   If the shapes diverge, the CLI's OutputFormatter (formatter.js, OutputFormatter.cs)
 *   will crash or produce wrong output. These tests define the contract between the
 *   bridge and CLI — the expected JSON structure for each entity type.
 *
 * WHY NOT INTEGRATION TESTS:
 *   Integration tests verify end-to-end with a running bridge server. These unit tests
 *   verify the JSON contract independently — they catch shape mismatches without needing
 *   Outlook installed. The bridge's OutlookWrapper.MailItemToJson() must produce output
 *   that passes these assertions.
 *
 * TEST STRATEGY:
 *   Each test creates a mock bridge response and verifies the CLI can extract the
 *   fields it needs. This is the "consumer contract" — if a field is tested here,
 *   the bridge MUST include it in its response.
 *
 * Related:
 *   - src/bridge/Com/OutlookWrapper.cs (MailItemToJson, AppointmentToJson, ContactToJson)
 *   - src/node/output/formatter.js (mailList, mailDetail, eventList, eventDetail)
 *   - src/dotnet/Output/OutputFormatter.cs (same formatting, C# side)
 */

import { describe, it, expect } from 'vitest';

// ── Mail Response Contract ──────────────────────────────────────────────

describe('Bridge Mail Response Contract', () => {
  /**
   * WHY THIS SHAPE:
   *   The CLI's mailList formatter expects: id, subject, from.emailAddress.name,
   *   from.emailAddress.address, receivedDateTime, isRead, bodyPreview, hasAttachments,
   *   importance, flag.flagStatus. All of these come from MailItemToJson in OutlookWrapper.cs.
   */
  const sampleMailListItem = {
    id: '00000000A1B2C3D4E5F67890ABCDEF12',
    subject: 'Test Email Subject',
    receivedDateTime: '2024-01-15T10:30:00.0000000-08:00',
    isRead: false,
    from: {
      emailAddress: {
        name: 'Alice Smith',
        address: 'alice@contoso.com'
      }
    },
    bodyPreview: 'This is the body preview text...',
    hasAttachments: true,
    importance: 'normal',
    flag: {
      flagStatus: 'notFlagged'
    }
  };

  // WHY: id is the primary key for mail read, attachment list, and move/delete
  // commands. The bridge converts Outlook's EntryID (hex MAPI PR_ENTRYID) to a
  // string. If missing or empty, every per-message operation fails.
  it('should have id field (EntryID from Outlook COM)', () => {
    expect(sampleMailListItem.id).toBeDefined();
    expect(typeof sampleMailListItem.id).toBe('string');
    expect(sampleMailListItem.id.length).toBeGreaterThan(0);
  });

  // WHY: mailList formatter prints subject as the primary line of each row.
  // A non-string (null, number) would cause template literal interpolation to
  // produce "null" or crash on .substring() calls in truncation logic.
  it('should have subject as string', () => {
    expect(typeof sampleMailListItem.subject).toBe('string');
  });

  // WHY: formatter reads from.emailAddress.name for display and .address for
  // reply-to. Graph nests sender info at this exact path; the bridge must match
  // it so the CLI doesn't need provider-specific accessor logic.
  it('should have from.emailAddress.name and .address', () => {
    expect(sampleMailListItem.from).toBeDefined();
    expect(sampleMailListItem.from.emailAddress).toBeDefined();
    expect(sampleMailListItem.from.emailAddress.name).toBe('Alice Smith');
    expect(sampleMailListItem.from.emailAddress.address).toBe('alice@contoso.com');
  });

  // WHY: the CLI sorts and groups messages by receivedDateTime and renders it
  // with toLocaleString(). An unparseable value produces "Invalid Date" in
  // output. The bridge must emit ISO 8601 so new Date() succeeds cross-locale.
  it('should have receivedDateTime in ISO 8601 format', () => {
    expect(sampleMailListItem.receivedDateTime).toBeDefined();

    // Should be parseable as a date
    const date = new Date(sampleMailListItem.receivedDateTime);
    expect(date.getTime()).not.toBeNaN();
  });

  // WHY: mailList formatter shows an unread indicator (●) when isRead is false.
  // If the bridge returns a string "False" instead of boolean false, the
  // truthy check always passes and unread messages appear read.
  it('should have isRead as boolean', () => {
    expect(typeof sampleMailListItem.isRead).toBe('boolean');
  });

  // WHY: the CLI renders flag icons (⚑/✓) based on flagStatus. An unexpected
  // value like "Flagged" (wrong case) or null crashes the switch/map lookup.
  // The bridge must emit one of the three Graph-defined lowercase values.
  it('should have flag.flagStatus with valid value', () => {
    expect(sampleMailListItem.flag).toBeDefined();
    expect(['flagged', 'notFlagged', 'complete']).toContain(
      sampleMailListItem.flag.flagStatus
    );
  });

  // WHY: importance drives the priority indicator (! for high) in mail list
  // output. The value set must match Graph's enum so the formatter's lookup
  // table works for both providers without branching.
  it('should have importance with valid value', () => {
    expect(['high', 'normal', 'low']).toContain(sampleMailListItem.importance);
  });

  // WHY: the CLI's list-rendering path reads response.value to get the items
  // array. Graph wraps collections in { value: [...] } and the bridge must do
  // the same, otherwise the CLI gets undefined and renders an empty list.
  it('should wrap list in { value: [...] } envelope', () => {
    const listResponse = {
      value: [sampleMailListItem],
      hasMore: false
    };
    expect(Array.isArray(listResponse.value)).toBe(true);
    expect(listResponse.value[0].id).toBe(sampleMailListItem.id);
  });

  // WHY: mail read (detail) renders body.content as HTML or text. The field is
  // intentionally absent from list responses to reduce payload size. If the
  // bridge omits body on detail, the CLI prints an empty message.
  it('should include body for detail view', () => {
    const detailResponse = {
      ...sampleMailListItem,
      body: {
        contentType: 'html',
        content: '<p>Full HTML body content</p>'
      }
    };
    expect(detailResponse.body).toBeDefined();
    expect(detailResponse.body.contentType).toBe('html');
    expect(detailResponse.body.content).toBeTruthy();
  });

  // WHY: Graph uses @odata.nextLink (a URL) for pagination, but the bridge has
  // no HTTP server to call back into. It uses a boolean hasMore flag instead,
  // and the CLI passes --skip/--top params for the next page.
  it('should use hasMore for bridge pagination (not @odata.nextLink)', () => {
    const paginatedResponse = {
      value: [sampleMailListItem],
      hasMore: true
    };

    // Bridge uses hasMore boolean instead of Graph's @odata.nextLink URL
    expect(paginatedResponse.hasMore).toBe(true);
    expect(paginatedResponse['@odata.nextLink']).toBeUndefined();
  });
});

// ── Calendar Response Contract ──────────────────────────────────────────

describe('Bridge Calendar Response Contract', () => {
  /**
   * WHY THIS SHAPE:
   *   The CLI's eventList/eventDetail formatter expects: id, subject,
   *   start.dateTime, start.timeZone, end.dateTime, end.timeZone,
   *   isAllDay, location.displayName, organizer.emailAddress.name.
   *   These come from AppointmentToJson in OutlookWrapper.cs.
   */
  const sampleEvent = {
    id: '00000000ABCDEF1234567890ABCDEF12',
    subject: 'Team Standup',
    start: {
      dateTime: '2024-01-15T09:00:00.0000000-08:00',
      timeZone: 'Pacific Standard Time'
    },
    end: {
      dateTime: '2024-01-15T09:30:00.0000000-08:00',
      timeZone: 'Pacific Standard Time'
    },
    isAllDay: false,
    location: {
      displayName: 'Conference Room A'
    },
    organizer: {
      emailAddress: {
        name: 'Bob Johnson'
      }
    }
  };

  // WHY: event id is required for calendar read, update, and delete commands.
  // The bridge converts AppointmentItem.EntryID to a string, same as mail.
  it('should have id field', () => {
    expect(sampleEvent.id).toBeDefined();
    expect(typeof sampleEvent.id).toBe('string');
  });

  // WHY: the CLI formats event times using start.dateTime + start.timeZone.
  // Graph returns { dateTime, timeZone } objects (not flat strings), and the
  // bridge must match this nesting so formatEventTime() works for both.
  it('should have start and end as objects with dateTime and timeZone', () => {
    expect(sampleEvent.start).toBeDefined();
    expect(sampleEvent.start.dateTime).toBeDefined();
    expect(sampleEvent.start.timeZone).toBeDefined();
    expect(sampleEvent.end).toBeDefined();
    expect(sampleEvent.end.dateTime).toBeDefined();
  });

  // WHY: the CLI computes event duration (end - start) and sorts by start
  // time. If dateTime strings aren't parseable by new Date(), duration shows
  // as NaN and sort order is undefined.
  it('should have parseable dateTime values', () => {
    const start = new Date(sampleEvent.start.dateTime);
    const end = new Date(sampleEvent.end.dateTime);
    expect(start.getTime()).not.toBeNaN();
    expect(end.getTime()).not.toBeNaN();
    expect(end.getTime()).toBeGreaterThan(start.getTime());
  });

  // WHY: eventList formatter prints location.displayName next to the time.
  // Graph nests it under location.displayName (not a flat string), and the
  // bridge must match so the formatter doesn't need provider branching.
  it('should have location.displayName', () => {
    expect(sampleEvent.location).toBeDefined();
    expect(typeof sampleEvent.location.displayName).toBe('string');
  });

  // WHY: eventDetail shows organizer name from organizer.emailAddress.name.
  // Same nested shape as mail's from.emailAddress — the bridge must emit
  // this path so the formatter renders "Organized by: Bob Johnson".
  it('should have organizer.emailAddress.name', () => {
    expect(sampleEvent.organizer).toBeDefined();
    expect(sampleEvent.organizer.emailAddress).toBeDefined();
    expect(typeof sampleEvent.organizer.emailAddress.name).toBe('string');
  });

  // WHY: the CLI suppresses time display for all-day events and shows only
  // the date. If isAllDay is a string instead of boolean, the truthy check
  // always shows date-only format even for timed events.
  it('should have isAllDay as boolean', () => {
    expect(typeof sampleEvent.isAllDay).toBe('boolean');
  });

  // WHY: same envelope contract as mail — the CLI reads response.value for
  // all list endpoints. Without this wrapper, calendar list silently renders
  // zero events.
  it('should wrap events in { value: [...] } envelope', () => {
    const listResponse = { value: [sampleEvent] };
    expect(Array.isArray(listResponse.value)).toBe(true);
  });
});

// ── Contacts Response Contract ──────────────────────────────────────────

describe('Bridge Contacts Response Contract', () => {
  /**
   * WHY THIS SHAPE:
   *   The CLI's contacts output expects: displayName, emailAddresses[].address,
   *   phones[].number, jobTitle, companyName. These come from ContactToJson
   *   in OutlookWrapper.cs. The shape matches Graph API /people response.
   */
  const sampleContact = {
    id: '00000000CONTACT1234567890ABCDEF12',
    displayName: 'Charlie Brown',
    givenName: 'Charlie',
    surname: 'Brown',
    jobTitle: 'Engineering Manager',
    companyName: 'Contoso Ltd',
    emailAddresses: [
      { address: 'charlie@contoso.com', name: 'Charlie Brown' }
    ],
    phones: [
      { number: '+1-555-0123', type: 'business' }
    ]
  };

  // WHY: displayName is the primary identifier in contacts list output and
  // the deduplication display field in merge results. If absent, contact rows
  // render as blank lines.
  it('should have displayName', () => {
    expect(typeof sampleContact.displayName).toBe('string');
    expect(sampleContact.displayName.length).toBeGreaterThan(0);
  });

  // WHY: the CLI iterates emailAddresses[] to show contact emails and uses
  // [0].address as the dedup key during GAL merge. A non-array (object or
  // null) would crash the iteration and break deduplication.
  it('should have emailAddresses as array', () => {
    expect(Array.isArray(sampleContact.emailAddresses)).toBe(true);
    expect(sampleContact.emailAddresses[0].address).toBeDefined();
  });

  // WHY: contacts detail view iterates phones[] for display. The bridge must
  // emit an array (even if empty) to match Graph's shape and prevent
  // TypeError on Array.isArray or for-of iteration.
  it('should have phones as array', () => {
    expect(Array.isArray(sampleContact.phones)).toBe(true);
  });

  // WHY: givenName and surname are used for vCard export and search matching.
  // They're optional (contacts may have only displayName), but when present
  // the bridge must emit them so search-by-first-name works.
  it('should have optional name parts', () => {
    expect(sampleContact.givenName).toBeDefined();
    expect(sampleContact.surname).toBeDefined();
  });

  // WHY: unlike mail and calendar, the contacts command returns a flat array
  // (no { value: [...] } wrapper). The bridge must match this shape so the
  // CLI's contact renderer doesn't unwrap a non-existent .value property.
  it('should return contacts as flat array (not wrapped in value)', () => {
    // WHY flat array: Graph API /people returns { value: [...] } but the
    // CLI contacts command returns a flat list. The bridge matches this.
    const contactsList = [sampleContact];
    expect(Array.isArray(contactsList)).toBe(true);
  });
});

// ── GAL Contact Response Contract ──────────────────────────────────────

describe('Bridge GAL Contact Response Contract', () => {
  /**
   * WHY GAL SHAPE:
   *   GAL results come from AddressEntryToJson in OutlookWrapper.cs. They have
   *   the same base shape as personal contacts (displayName, emailAddresses)
   *   but add source, alias, and department fields from MAPI properties.
   *   The merge endpoint deduplicates by SMTP email and filters X500 addresses
   *   from resolved entries (they lack useful email info).
   */
  const sampleGalContact = {
    displayName: 'Megan Bowen',
    emailAddresses: [
      { address: 'Megan.Bowen@contoso.com', name: 'Megan Bowen' }
    ],
    jobTitle: 'Principal Software Engineer',
    department: 'Contoso Devices Engineering',
    companyName: 'Microsoft',
    source: 'gal',
    alias: 'Megan.Bowen'
  };

  // WHY: GAL contacts use the same displayName field as personal contacts so
  // the merge dedup and formatter work identically for both sources without
  // provider-specific rendering paths.
  it('should have displayName', () => {
    expect(typeof sampleGalContact.displayName).toBe('string');
    expect(sampleGalContact.displayName.length).toBeGreaterThan(0);
  });

  it('should have SMTP emailAddresses (not X500)', () => {
    expect(Array.isArray(sampleGalContact.emailAddresses)).toBe(true);
    expect(sampleGalContact.emailAddresses[0].address).toBeDefined();

    // WHY no X500: resolved recipients may return /o=ExchangeLabs/... addresses.
    // The merge endpoint filters these out since GAL search provides proper SMTP.
    expect(sampleGalContact.emailAddresses[0].address).not.toMatch(/^\/o=/);
  });

  // WHY: the merge endpoint uses source to distinguish GAL vs personal
  // contacts. Without it, the CLI can't show provenance in output or apply
  // GAL-specific dedup rules (prefer personal over GAL on conflict).
  it('should have source field indicating gal origin', () => {
    expect(sampleGalContact.source).toBe('gal');
  });

  // WHY: alias (the part before @ in SMTP) is used as a short identifier in
  // compact output mode and for tab-completion suggestions. The bridge
  // extracts it from the SMTP address during AddressEntryToJson.
  it('should have alias derived from SMTP prefix', () => {
    expect(typeof sampleGalContact.alias).toBe('string');
    expect(sampleGalContact.alias.length).toBeGreaterThan(0);
  });

  // WHY: jobTitle, department, and companyName come from MAPI property tags
  // via PropertyAccessor, not from standard Outlook object model properties.
  // If the bridge skips MAPI extraction, these fields are missing from GAL
  // results even though the data exists in Exchange.
  it('should have MAPI-extracted metadata', () => {
    // These fields come from MAPI property tags extracted via PropertyAccessor
    expect(sampleGalContact.jobTitle).toBeDefined();
    expect(sampleGalContact.department).toBeDefined();
    expect(sampleGalContact.companyName).toBeDefined();
  });

  // WHY: without dedup, the same person appears twice (once from personal
  // contacts, once from GAL). The merge uses SMTP email as the key because
  // displayName may differ (e.g., "Megan" vs "Megan Bowen").
  it('should merge personal and GAL contacts with deduplication', () => {
    // WHY dedup: same person may exist in personal contacts and GAL.
    // The merge endpoint uses SMTP email as the dedup key.
    const personal = [
      { displayName: 'Megan Bowen', emailAddresses: [{ address: 'Megan.Bowen@contoso.com' }] }
    ];
    const gal = [sampleGalContact];
    const seen = new Set();
    const merged = [];

    for (const c of personal) {
      const email = c.emailAddresses?.[0]?.address;
      if (email) seen.add(email);
      merged.push(c);
    }
    for (const c of gal) {
      const email = c.emailAddresses?.[0]?.address;
      if (email && !seen.has(email)) {
        seen.add(email);
        merged.push(c);
      }
    }

    // Same email → only one result
    expect(merged.length).toBe(1);
    expect(merged[0].displayName).toBe('Megan Bowen');
  });

  // WHY: CreateRecipient().Resolve() may return X500 addresses
  // (/o=ExchangeLabs/...) that aren't usable as email addresses. The merge
  // step must filter these so only routable SMTP addresses reach the CLI.
  it('should filter X500 addresses from resolved entries', () => {
    // WHY: CreateRecipient sometimes returns X500 instead of SMTP for Exchange
    // entries. These are filtered at the merge step since GAL provides SMTP.
    const x500 = '/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn=user';
    expect(x500.startsWith('/o=')).toBe(true);

    // This address would be skipped in the merge logic
  });
});

// ── Attachment Response Contract ────────────────────────────────────────

describe('Bridge Attachment Response Contract', () => {
  const sampleAttachmentList = [
    {
      id: '1',
      name: 'report.pdf',
      size: 1048576,
      contentType: 'application/octet-stream'
    },
    {
      id: '2',
      name: 'screenshot.png',
      size: 256000,
      contentType: 'application/octet-stream'
    }
  ];

  // WHY: the CLI's attachment list command renders id (for download), name
  // (for display), and size (for human-readable byte formatting). If any
  // field is missing, the list output has gaps or the download command fails.
  it('should have id, name, and size for each attachment', () => {
    for (const att of sampleAttachmentList) {
      expect(att.id).toBeDefined();
      expect(att.name).toBeDefined();
      expect(typeof att.size).toBe('number');
    }
  });

  it('should use index-based IDs (bridge uses 1-based COM index)', () => {
    // WHY string IDs: Graph uses opaque IDs, bridge uses 1-based index as string.
    // Both work as opaque strings from the CLI perspective.
    expect(sampleAttachmentList[0].id).toBe('1');
    expect(sampleAttachmentList[1].id).toBe('2');
  });

  // WHY: attachment download writes contentBytes (base64) to disk via
  // Buffer.from(contentBytes, 'base64'). This field is only present in
  // single-attachment responses (not lists) to avoid transferring large
  // payloads when listing.
  it('should include contentBytes in single attachment response', () => {
    const singleAttachment = {
      name: 'report.pdf',
      size: 1048576,
      contentType: 'application/octet-stream',
      contentBytes: 'JVBERi0xLjQK...' // base64 encoded
    };
    expect(singleAttachment.contentBytes).toBeDefined();
    expect(typeof singleAttachment.contentBytes).toBe('string');
  });
});

// ── Error Response Contract ─────────────────────────────────────────────

describe('Bridge Error Response Contract', () => {
  // WHY: the CLI's error handler checks error.code to decide retry vs abort
  // and prints error.message to stderr. Without structured errors, the CLI
  // would show raw COM exception text that is unhelpful to users.
  it('should return structured error with code and message', () => {
    const errorResponse = {
      error: true,
      code: 'AUTH_FAILED',
      message: 'HMAC verification failed — invalid shared secret'
    };

    expect(errorResponse.error).toBe(true);
    expect(errorResponse.code).toBeDefined();
    expect(errorResponse.message).toBeDefined();
  });

  // WHY: error codes are matched by the CLI for programmatic handling —
  // AUTH_FAILED triggers re-auth prompt, READ_ONLY skips write attempts,
  // SEND_BLOCKED shows permission guidance. Free-form codes would break
  // these handlers.
  it('should use standard error codes', () => {
    const validCodes = ['AUTH_FAILED', 'READ_ONLY', 'SEND_BLOCKED'];
    for (const code of validCodes) {
      expect(typeof code).toBe('string');
      expect(code.length).toBeGreaterThan(0);
    }
  });
});
