import { describe, it, expect, vi, beforeEach } from 'vitest';
import { readCurrentEmail, insertReplyBody, applyCategories, getEmailContext, addItemChangedHandler, removeItemChangedHandler } from '../src/taskpane/office-mail';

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
});

describe('insertReplyBody', () => {
  it('InsertReplyBody_WhenSucceeds_ResolvesWithoutValue', async () => {
    vi.mocked(Office.context.mailbox.item.body.setAsync).mockImplementation((_t: unknown, _o: unknown, cb: (r: { status: string }) => void) => {
      cb({ status: 'succeeded' });
      });

    await expect(insertReplyBody('Reply text here')).resolves.toBeUndefined();
    });

  it('InsertReplyBody_WhenFails_ThrowsError', async () => {
    vi.mocked(Office.context.mailbox.item.body.setAsync).mockImplementation((_t: unknown, _o: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
      cb({ status: 'failed', error: { message: 'Compose not active' } });
      });

    await expect(insertReplyBody('text')).rejects.toThrow('Failed to insert reply: Compose not active');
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
    const handler = vi.fn();
    removeItemChangedHandler(handler);

    const removeMock = vi.mocked(Office.context.mailbox.removeHandlerAsync);
    expect(removeMock).toHaveBeenCalledTimes(1);
    expect(removeMock.mock.calls[0][0]).toBe(Office.EventType.ItemChanged);
    expect(removeMock.mock.calls[0][1]).toEqual({ handler });
  });
});
