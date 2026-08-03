import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  readCurrentEmail,
  insertReplyBody,
  getComposeBodyHtml,
  applyCategories,
  getEmailContext,
  hasActiveMailItem,
  isComposeMode,
  addItemChangedHandler,
  removeItemChangedHandler,
  listAttachments,
  readAttachmentText,
} from '../src/taskpane/office-mail';

describe('hasActiveMailItem', () => {
  it('HasActiveMailItem_WhenItemPresent_ReturnsTrue', () => {
    expect(hasActiveMailItem()).toBe(true);
  });

  it('HasActiveMailItem_WhenNoItem_ReturnsFalse', () => {
    const original = Office.context.mailbox.item;
    // @ts-expect-error simulating no active mail item
    Office.context.mailbox.item = undefined;
    try {
      expect(hasActiveMailItem()).toBe(false);
    } finally {
      Office.context.mailbox.item = original;
    }
  });
});

describe('isComposeMode', () => {
  it('IsComposeMode_WhenSubjectIsObjectWithGetAsync_ReturnsTrue', () => {
    // The shared mock's default item.subject is a Subject object (getAsync),
    // matching a compose surface — same discriminant as readCurrentEmail.
    expect(isComposeMode()).toBe(true);
  });

  it('IsComposeMode_WhenSubjectIsString_ReturnsFalse', () => {
    const original = Office.context.mailbox.item.subject;
    // @ts-expect-error simulating read-mode subject (a plain string)
    Office.context.mailbox.item.subject = 'Read-mode subject';
    try {
      expect(isComposeMode()).toBe(false);
    } finally {
      Office.context.mailbox.item.subject = original;
    }
  });

  it('IsComposeMode_WhenNoItem_ReturnsFalse', () => {
    const original = Office.context.mailbox.item;
    // @ts-expect-error simulating no active mail item
    Office.context.mailbox.item = undefined;
    try {
      expect(isComposeMode()).toBe(false);
    } finally {
      Office.context.mailbox.item = original;
    }
  });
});

describe('readCurrentEmail', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    });

  it('ReadCurrentEmail_WhenBodyAndSubjectSucceed_ReturnsEmailContext', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'Email body text here' });
      });
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation((cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'Meeting tomorrow' });
      });

    const result = await readCurrentEmail();

    expect(result.body).toBe('Email body text here');
    expect(result.subject).toBe('Meeting tomorrow');
    expect(result.from).toBe('sender@example.com');
    expect(result.fromDisplayName).toBe('Sender');
    });

  it('ReadCurrentEmail_WhenFromHasNoDisplayName_ReturnsEmptyString', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'body' });
      });
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation((cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'subject' });
      });
    const originalFrom = Office.context.mailbox.item.from;
    const originalSender = Office.context.mailbox.item.sender;
    // @ts-expect-error simulating both from and sender with no displayName —
    // readCurrentEmail falls back from `from` to `sender`, so both must be
    // cleared to exercise the "no display name at all" case.
    Office.context.mailbox.item.from = { emailAddress: 'sender@example.com' };
    // @ts-expect-error same as above
    Office.context.mailbox.item.sender = { emailAddress: 'sender@example.com' };
    try {
      const result = await readCurrentEmail();
      expect(result.fromDisplayName).toBe('');
    } finally {
      Office.context.mailbox.item.from = originalFrom;
      Office.context.mailbox.item.sender = originalSender;
    }
    });

  it('ReadCurrentEmail_WhenBodyFails_ThrowsError', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
      cb({ status: 'failed', error: { message: 'Permission denied' } });
      });

    await expect(readCurrentEmail()).rejects.toThrow('Failed to read email body: Permission denied');
    });

  it('ReadCurrentEmail_WhenSubjectFails_ThrowsError', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'body' });
      });
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation((cb: (r: { status: string; error: { message: string } }) => void) => {
      cb({ status: 'failed', error: { message: 'Read error' } });
      });

    await expect(readCurrentEmail()).rejects.toThrow('Failed to read email subject: Read error');
    });

  it('ReadCurrentEmail_WithItemId_ConvertsToRestV2Id', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'body' });
      });
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation((cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'subject' });
      });
    // @ts-expect-error test-only field, not in the base mock
    Office.context.mailbox.item.itemId = 'ews-id-123';
    try {
      const result = await readCurrentEmail();
      expect(result.id).toBe('rest-ews-id-123');
      expect(Office.context.mailbox.convertToRestId).toHaveBeenCalledWith(
        'ews-id-123',
        Office.MailboxEnums.RestVersion.v2_0
      );
    } finally {
      // @ts-expect-error cleanup
      delete Office.context.mailbox.item.itemId;
    }
    });

  it('ReadCurrentEmail_WithNoItemId_LeavesIdUndefined', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'body' });
      });
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation((cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'subject' });
      });

    const result = await readCurrentEmail();

    expect(result.id).toBeUndefined();
    });

  it('ReadCurrentEmail_WhenRestIdConversionThrows_DegradesToUndefinedIdNeverThrows', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'body' });
      });
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation((cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: 'subject' });
      });
    // @ts-expect-error test-only field
    Office.context.mailbox.item.itemId = 'malformed-id';
    vi.mocked(Office.context.mailbox.convertToRestId).mockImplementationOnce(() => {
      throw new Error('bad id format');
    });
    try {
      const result = await readCurrentEmail();
      expect(result.id).toBeUndefined();
      expect(result.body).toBe('body');
    } finally {
      // @ts-expect-error cleanup
      delete Office.context.mailbox.item.itemId;
    }
    });

  // Read mode (an opened/selected message): item.subject is a plain string, NOT
  // a Subject object with getAsync (that shape is compose-only). Reading it must
  // not call getAsync — doing so throws "subject.getAsync is not a function",
  // which getEmailContext swallowed to null (the "no email context" bug).
  it('ReadCurrentEmail_WhenSubjectIsStringReadMode_ReturnsSubjectWithoutCallingGetAsync', async () => {
    const original = Office.context.mailbox.item.subject;
    // @ts-expect-error simulating read-mode subject (a plain string)
    Office.context.mailbox.item.subject = 'Read-mode subject';
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'Body content' });
      }
    );
    try {
      const result = await readCurrentEmail();
      expect(result.subject).toBe('Read-mode subject');
      expect(result.body).toBe('Body content');
    } finally {
      Office.context.mailbox.item.subject = original;
    }
  });
});

describe('insertReplyBody', () => {
  function captureSetAsyncCall(): { html: string; options: { coercionType: string } } {
    const calls = vi.mocked(Office.context.mailbox.item.body.setAsync).mock.calls;
    const call = calls[calls.length - 1];
    return { html: call[0] as string, options: call[1] as { coercionType: string } };
  }

  beforeEach(() => {
    vi.mocked(Office.context.mailbox.item.body.setAsync).mockReset();
    vi.mocked(Office.context.mailbox.item.body.setAsync).mockImplementation(
      (_t: unknown, _o: unknown, cb: (r: { status: string }) => void) => {
        cb({ status: 'succeeded' });
      }
    );
  });

  it('InsertReplyBody_WhenSucceeds_ResolvesWithoutValue', async () => {
    await expect(insertReplyBody('Reply text here')).resolves.toBeUndefined();
  });

  it('InsertReplyBody_UsesHtmlCoercion_NotText', async () => {
    await insertReplyBody('Reply text here');
    expect(captureSetAsyncCall().options.coercionType).toBe(Office.CoercionType.Html);
  });

  it('InsertReplyBody_WithNewlines_ConvertsEachToABrTag', async () => {
    await insertReplyBody('Hi Sam,\n\nThanks for the update.\n\nBest,\nAlex');
    expect(captureSetAsyncCall().html).toBe(
      '<div>Hi Sam,<br><br>Thanks for the update.<br><br>Best,<br>Alex</div>'
    );
  });

  it('InsertReplyBody_WithHtmlSpecialCharacters_EscapesThem', async () => {
    await insertReplyBody('Ben & Jerry\'s <deal> was great');
    expect(captureSetAsyncCall().html).toBe(
      '<div>Ben &amp; Jerry\'s &lt;deal&gt; was great</div>'
    );
  });

  it('InsertReplyBody_WithPreserveTailHtml_AppendsItAfterTheText', async () => {
    await insertReplyBody('New draft text', '<div id="Signature">Best, Alex</div>');
    expect(captureSetAsyncCall().html).toBe(
      '<div>New draft text</div><div id="Signature">Best, Alex</div>'
    );
  });

  it('InsertReplyBody_WithoutPreserveTailHtml_OmitsIt', async () => {
    await insertReplyBody('New draft text');
    expect(captureSetAsyncCall().html).toBe('<div>New draft text</div>');
  });

  it('InsertReplyBody_WhenFails_ThrowsError', async () => {
    vi.mocked(Office.context.mailbox.item.body.setAsync).mockImplementation((_t: unknown, _o: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
      cb({ status: 'failed', error: { message: 'Compose not active' } });
      });

    await expect(insertReplyBody('text')).rejects.toThrow('Failed to insert reply: Compose not active');
    });
});

describe('getComposeBodyHtml', () => {
  it('GetComposeBodyHtml_WhenSucceeds_ResolvesWithHtmlValue', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string; value: string }) => void) => {
      cb({ status: 'succeeded', value: '<div id="Signature">Best, Alex</div>' });
    });

    await expect(getComposeBodyHtml()).resolves.toBe('<div id="Signature">Best, Alex</div>');
  });

  it('GetComposeBodyHtml_WhenFails_ResolvesWithEmptyString', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation((_: unknown, cb: (r: { status: string }) => void) => {
      cb({ status: 'failed' });
    });

    await expect(getComposeBodyHtml()).resolves.toBe('');
  });

  it('GetComposeBodyHtml_WhenNoItem_ResolvesWithEmptyString', async () => {
    const original = Office.context.mailbox.item;
    // @ts-expect-error simulating no active mail item
    Office.context.mailbox.item = undefined;
    try {
      await expect(getComposeBodyHtml()).resolves.toBe('');
    } finally {
      Office.context.mailbox.item = original;
    }
  });
});

describe('applyCategories', () => {
  it('ApplyCategories_WhenSucceeds_ResolvesWithoutValue', async () => {
    vi.mocked(Office.context.mailbox.item.categories.addAsync).mockImplementation((_: unknown, cb: (r: { status: string }) => void) => {
      cb({ status: 'succeeded' });
      });

    await expect(applyCategories(['Work', 'Urgent'])).resolves.toBeUndefined();
    expect(Office.context.mailbox.item.categories.addAsync).toHaveBeenCalledWith(
       ['Work', 'Urgent'],
      expect.any(Function)
      );
    });

  it('ApplyCategories_WhenFails_ThrowsError', async () => {
    vi.mocked(Office.context.mailbox.item.categories.addAsync).mockImplementation((_: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
      cb({ status: 'failed', error: { message: 'Category not found' } });
      });

    await expect(applyCategories(['Unknown'])).rejects.toThrow('Failed to apply categories: Category not found');
    });
});

describe('getEmailContext', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    });

  it('GetEmailContext_WhenItemIsActive_ReturnsEmailContext', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation(
       (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'Body content' });
        }
       );
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation(
        (cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'Test subject' });
        }
       );

    const result = await getEmailContext();

    expect(result).not.toBeNull();
    expect(result?.subject).toBe('Test subject');
    expect(result?.body).toBe('Body content');
    expect(result?.from).toBe('sender@example.com');
    });

  it('GetEmailContext_WhenSubjectIsStringReadMode_ReturnsContext', async () => {
    const original = Office.context.mailbox.item.subject;
    // @ts-expect-error simulating read-mode subject (a plain string)
    Office.context.mailbox.item.subject = 'Live subject';
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'Live body' });
      }
    );
    try {
      const result = await getEmailContext();
      expect(result).not.toBeNull();
      expect(result?.subject).toBe('Live subject');
      expect(result?.body).toBe('Live body');
    } finally {
      Office.context.mailbox.item.subject = original;
    }
  });

  it('GetEmailContext_WhenReadCurrentEmailThrows_ReturnsNull', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation(
        (_: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
        cb({ status: 'failed', error: { message: 'No item' } });
        }
       );

    const result = await getEmailContext();

    expect(result).toBeNull();
    });
});

describe('listAttachments', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    Office.context.mailbox.item.attachments = [];
  });

  it('ListAttachments_WhenAttachmentsExist_ReturnsMetadata', async () => {
    Office.context.mailbox.item.attachments = [
      { id: 'att1', name: 'notes.txt', contentType: 'text/plain', size: 42, isInline: false },
      { id: 'att2', name: 'photo.png', contentType: 'image/png', size: 2048, isInline: true },
    ];

    const result = await listAttachments();

    expect(result).toEqual([
      { id: 'att1', name: 'notes.txt', contentType: 'text/plain', size: 42, isInline: false },
      { id: 'att2', name: 'photo.png', contentType: 'image/png', size: 2048, isInline: true },
    ]);
  });

  it('ListAttachments_WhenNoAttachments_ReturnsEmptyArray', async () => {
    Office.context.mailbox.item.attachments = [];
    const result = await listAttachments();
    expect(result).toEqual([]);
  });
});

describe('readAttachmentText', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    Office.context.mailbox.item.attachments = [];
  });

  it('ReadAttachmentText_WithTextAttachment_DecodesBase64Content', async () => {
    Office.context.mailbox.item.attachments = [
      { id: 'att1', name: 'notes.txt', contentType: 'text/plain', size: 11, isInline: false },
    ];
    const base64 = Buffer.from('Hello world', 'utf-8').toString('base64');
    vi.mocked(Office.context.mailbox.item.getAttachmentContentAsync).mockImplementation(
      (_id: string, cb: (r: { status: string; value: { content: string; format: string } }) => void) => {
        cb({ status: 'succeeded', value: { content: base64, format: 'base64' } });
      }
    );

    const text = await readAttachmentText('att1');

    expect(text).toBe('Hello world');
  });

  it('ReadAttachmentText_WithImageAttachment_ReturnsMetadataWithoutContent', async () => {
    Office.context.mailbox.item.attachments = [
      { id: 'att2', name: 'photo.png', contentType: 'image/png', size: 2048, isInline: true },
    ];

    const text = await readAttachmentText('att2');

    const parsed = JSON.parse(text);
    expect(parsed.name).toBe('photo.png');
    expect(parsed.content).toBeNull();
    expect(Office.context.mailbox.item.getAttachmentContentAsync).not.toHaveBeenCalled();
  });

  it('ReadAttachmentText_WhenAttachmentNotFound_ThrowsError', async () => {
    Office.context.mailbox.item.attachments = [];
    await expect(readAttachmentText('missing')).rejects.toThrow('Attachment not found: missing');
  });

  it('ReadAttachmentText_WhenGetContentFails_ThrowsError', async () => {
    Office.context.mailbox.item.attachments = [
      { id: 'att1', name: 'notes.txt', contentType: 'text/plain', size: 11, isInline: false },
    ];
    vi.mocked(Office.context.mailbox.item.getAttachmentContentAsync).mockImplementation(
      (_id: string, cb: (r: { status: string; error: { message: string } }) => void) => {
        cb({ status: 'failed', error: { message: 'Attachment not available' } });
      }
    );

    await expect(readAttachmentText('att1')).rejects.toThrow(
      'Failed to read attachment: Attachment not available'
    );
  });
});

describe('office-mail ItemChanged handlers', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('addItemChangedHandler_WhenCalled_RegistersItemChangedHandler', () => {
    const handler = vi.fn();
    addItemChangedHandler(handler);

    const addMock = vi.mocked(Office.context.mailbox.addHandlerAsync);
    expect(addMock).toHaveBeenCalledTimes(1);
    expect(addMock.mock.calls[0][0]).toBe(Office.EventType.ItemChanged);
    expect(addMock.mock.calls[0][1]).toBe(handler);
  });

  it('removeItemChangedHandler_WhenCalled_UnregistersItemChangedHandler', () => {
    removeItemChangedHandler();

    const removeMock = vi.mocked(Office.context.mailbox.removeHandlerAsync);
    expect(removeMock).toHaveBeenCalledTimes(1);
    expect(removeMock.mock.calls[0][0]).toBe(Office.EventType.ItemChanged);
    expect(removeMock.mock.calls[0]).toHaveLength(1);
  });

  // ItemChanged needs Mailbox 1.5 and isn't available on every surface the
  // add-in now activates on (compose, appointments, older clients admitted by
  // the 1.3 manifest gate). A throw here used to abort ChatPanel's mount
  // effect, which also meant the cleanup never registered.
  it('addItemChangedHandler_WhenApiUnsupported_DoesNotThrow', () => {
    vi.mocked(Office.context.mailbox.addHandlerAsync).mockImplementationOnce(() => {
      throw new Error('The method is not supported for the current item type');
    });

    expect(() => addItemChangedHandler(vi.fn())).not.toThrow();
  });

  it('removeItemChangedHandler_WhenApiUnsupported_DoesNotThrow', () => {
    vi.mocked(Office.context.mailbox.removeHandlerAsync).mockImplementationOnce(() => {
      throw new Error('The method is not supported for the current item type');
    });

    expect(() => removeItemChangedHandler()).not.toThrow();
  });
});
