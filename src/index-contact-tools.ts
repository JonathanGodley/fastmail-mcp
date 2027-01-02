import { POSITION_TOOL_DESC, lenientBool, LENIENT_OBJECT_LIST_DESC, LENIENT_LIST_DESC } from './index-shared-descriptions.js';

// The contacts version of POSITION_PARAM_DESC, with the order a page follows (measured: #94).
const CONTACT_POSITION_PARAM_DESC =
  'Contacts to skip (0-based); omit it for the first page. Pass the previous response\'s `nextPosition`. Pages follow first name, then surname, then uid, compared byte by byte (capitals before lowercase, accented letters last), cards with no first name first. Past the end you get an empty page and the real total.';

// What the three contacts READ tools return.
const CONTACT_SHAPE_DESC =
  'Returns id, name, emails, phones, organization and notes, plus kind only when the card is not ' +
  'a person: no kind means an individual. A non-individual card (kind "group", "org" and others) ' +
  'is refused by update_contact and delete_contact. Each emails/phones entry is either a bare ' +
  'string or an {address, label} / {number, label} object, so handle both. verbose=true adds ' +
  'fields (see verbose); raw=true returns the JMAP cards, with kind on every card.';

const CONTACT_VERBOSE_PARAM_DESC =
  'Return each emails/phones entry whole (contexts, pref and the rest) and add addresses, ' +
  'photos, anniversaries, the links and onlineServices maps (URLs), and organizations, titles ' +
  'and notes as keyed maps (a title\'s organizationId is an organizations key); organization ' +
  'is still returned. kind then appears on every card, individuals included, so read its ' +
  'value. created, updated, note times and an anniversary\'s Timestamp date are strings in ' +
  'the configured zone with their offset.';

// The write tools state their success shape, because every one of them returns something a
// caller has to parse rather than a sentence.
const CONTACT_ECHO_DESC =
  'The echo is the original JMAP card in full, whatever verbose/raw say. It is not a restore: ' +
  'this server writes only a name, emails, phones, addresses and a note, so photos, titles, ' +
  'organizations, nicknames, URLs, anniversaries, group membership, uid and per-entry ' +
  'contexts/pref cannot be put back.';

const CONTACT_STATE_GUARD_DESC =
  ' Nothing is written if any contact in the account changed since the tool read the card ' +
  '(retry the call) or the server reports no state; the call fails saying so.';

export const CONTACT_TOOLS = [
      {
        name: 'list_contacts',
        description: 'List contacts, ordered by first name and then surname (see position). ' + CONTACT_SHAPE_DESC + ' ' + POSITION_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            limit: {
              type: ['number', 'string'],
              description: 'Most contacts to return (default: 20, max: 100). A larger value is quietly cut to 100; read on with position.',
              default: 20,
            },
            position: {
              type: ['number', 'string'],
              description: CONTACT_POSITION_PARAM_DESC,
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
      {
        name: 'get_contact',
        description: 'Get one contact by ID. ' + CONTACT_SHAPE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            contactId: {
              type: 'string',
              description: 'ID of the contact to retrieve',
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'search_contacts',
        description: 'Search contacts by name or email, ordered by first name and then surname (see position). ' + CONTACT_SHAPE_DESC + ' ' + POSITION_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            query: {
              type: 'string',
              description: 'Search query string',
            },
            limit: {
              type: ['number', 'string'],
              description: 'Most results to return (default: 20, max: 100). A larger value is quietly cut to 100; read on with position.',
              default: 20,
            },
            position: {
              type: ['number', 'string'],
              description: CONTACT_POSITION_PARAM_DESC,
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['query'],
        },
      },
      {
        name: 'create_contact',
        description: 'Create a contact; it needs a name or at least one email. Returns the card read back after the write, simplified unless verbose/raw say otherwise. If only that read-back fails, the result is the id with a note: the contact exists, so do not create it again. An empty array or blank string in any field is refused: omit the field instead.',
        inputSchema: {
          type: 'object',
          properties: {
            name: {
              type: ['object', 'string'],
              description: 'The contact\'s name: a full-name string ("Ada Lovelace"), or an object {given?, surname?, full?}. Required unless at least one email is given.',
              properties: {
                given: { type: 'string', description: 'Given (first) name.' },
                surname: { type: 'string', description: 'Surname (family name).' },
                full: { type: 'string', description: 'The whole name as one string.' },
              },
            },
            emails: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  address: { type: 'string', description: 'The email address.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "work" or "home".' },
                },
              },
              description: 'Email addresses, each a bare address or {address, label?}, none repeated.' + LENIENT_OBJECT_LIST_DESC,
            },
            phones: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  number: { type: 'string', description: 'The phone number.' },
                  label: { type: 'string', description: 'What this number is for, e.g. "mobile" or "work".' },
                },
              },
              description: 'Phone numbers, each a bare number or {number, label?}, none repeated.' + LENIENT_OBJECT_LIST_DESC,
            },
            addresses: {
              type: ['array', 'string'],
              items: {
                type: 'object',
                properties: {
                  full: { type: 'string', description: 'The whole postal address as one string.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "home".' },
                },
              },
              description: 'Postal addresses, as {full, label?} objects only.' + LENIENT_OBJECT_LIST_DESC,
            },
            notes: {
              type: 'string',
              description: 'A free-text note on the contact.',
            },
            addressBookId: {
              type: 'string',
              description: 'Address book to create the contact in. Omit to let the server use the account default.',
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return the original JMAP card instead of the simplified format'),
            },
          },
        },
      },
      {
        name: 'update_contact',
        description:
          'Update a contact, merging rather than overwriting: only the fields you pass change, and emails/phones entries keep the hidden fields of the stored entries they match. Returns {contact, previousCard}: the updated card (verbose/raw apply) and the card as it stood before. ' +
          CONTACT_ECHO_DESC +
          CONTACT_STATE_GUARD_DESC +
          ' A card whose kind is not individual (a group, an org, a location...) is refused. An empty array or blank string is refused: use clearFields.',
        inputSchema: {
          type: 'object',
          properties: {
            contactId: {
              type: 'string',
              description: 'ID of the contact to update',
            },
            name: {
              type: ['object', 'string'],
              description: 'New name, merged into the stored one: a string sets the full name and keeps the stored given/surname; {given?, surname?, full?} changes only the parts it names. Cannot be cleared.',
              properties: {
                given: { type: 'string', description: 'Given (first) name.' },
                surname: { type: 'string', description: 'Surname (family name).' },
                full: { type: 'string', description: 'The whole name as one string.' },
              },
            },
            emails: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  address: { type: 'string', description: 'The email address.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "work" or "home".' },
                },
              },
              description: 'The full set of addresses the card should end with, each a bare address or {address, label?}, none repeated. An entry matching a stored address keeps its hidden fields (contexts, pref). A stored entry you could not have named (an empty address, a stored duplicate) is kept; to remove one, clear the array with clearFields, then write it again. A different label is written as the entry\'s `label` while any `contexts` set stays, so other apps may still show the old one; a label cannot be removed. Dropping a stored entry and adding a new one in the same call is refused, listing the dropped entries to resend (or see allowEntryReplace).' + LENIENT_OBJECT_LIST_DESC,
            },
            phones: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  number: { type: 'string', description: 'The phone number.' },
                  label: { type: 'string', description: 'What this number is for, e.g. "mobile" or "work".' },
                },
              },
              description: 'The full set of numbers the card should end with, each a bare number or {number, label?}, none repeated; matched by number and merged exactly as `emails` is.' + LENIENT_OBJECT_LIST_DESC,
            },
            addresses: {
              type: ['array', 'string'],
              items: {
                type: 'object',
                properties: {
                  full: { type: 'string', description: 'The whole postal address as one string.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "home".' },
                },
              },
              description: 'Postal addresses, as {full, label?} objects only. They replace the stored set: nothing merges, and any field the stored entries carried is lost.' + LENIENT_OBJECT_LIST_DESC,
            },
            notes: {
              type: 'string',
              description: 'Replacement note text. A card storing several notes is refused.',
            },
            clearFields: {
              type: ['array', 'string'],
              items: { type: 'string', enum: ['emails', 'phones', 'addresses', 'notes'] },
              description: 'Fields to empty: emails, phones, addresses, notes. Not also as a value in the same call.' + LENIENT_LIST_DESC,
            },
            allowEntryReplace: {
              type: ['boolean', 'string'],
              description: lenientBool('Go ahead with an emails/phones edit that both drops a stored entry and adds a new one. That one array is then rewritten from what you sent, losing hidden fields (contexts, pref); previousCard still has them. Another array that merges cleanly still merges, and keeps what it would have kept.'),
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC + ' Applies to `contact` only.'),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return `contact` as the original JMAP card.'),
            },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'delete_contact',
        description:
          'Delete a contact. Irreversible: a contact does not go to Trash. Returns {deleted, deletedCard}: the id, and the card as it stood just before, which is the only copy left. ' +
          CONTACT_ECHO_DESC +
          CONTACT_STATE_GUARD_DESC +
          ' A card whose kind is not individual (a group, an org, a location, a device, an application) is refused, since this server cannot create one.',
        inputSchema: {
          type: 'object',
          properties: {
            contactId: {
              type: 'string',
              description: 'ID of the contact to delete',
            },
          },
          required: ['contactId'],
        },
      },
];
