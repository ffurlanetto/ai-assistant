export interface EmailContext {
  subject: string;
  body: string;
  from: string;
}

export async function readCurrentEmail(): Promise<EmailContext> {
  const item = Office.context.mailbox.item;
  if (!item) throw new Error("No active mail item");

  const body = await new Promise<string>((resolve, reject) => {
    item.body.getAsync(Office.CoercionType.Text, (result: Office.AsyncResult<string>) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        reject(new Error(`Failed to read email body: ${result.error?.message ?? "unknown"}`));
        return;
      }
      resolve(result.value ?? "");
    });
  });

  const subject = await new Promise<string>((resolve, reject) => {
    item.subject.getAsync((result: Office.AsyncResult<string>) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        reject(new Error(`Failed to read email subject: ${result.error?.message ?? "unknown"}`));
        return;
      }
      resolve(result.value ?? "");
    });
  });

  const from: string =
    (item.from as { emailAddress?: string } | undefined)?.emailAddress ??
    (item.sender as { emailAddress?: string } | undefined)?.emailAddress ??
    "";

  return { subject, body, from };
}

export async function insertReplyBody(text: string): Promise<void> {
  const item = Office.context.mailbox.item;
  if (!item) throw new Error("No active mail item");
  return new Promise((resolve, reject) => {
    item.body.setAsync(
      text,
      { coercionType: Office.CoercionType.Text },
      (result: Office.AsyncResult<void>) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(`Failed to insert reply: ${result.error?.message ?? "unknown"}`));
          return;
        }
        resolve();
      }
    );
  });
}

export async function applyCategories(categories: string[]): Promise<void> {
  const item = Office.context.mailbox.item;
  if (!item) throw new Error("No active mail item");
  return new Promise((resolve, reject) => {
    item.categories.addAsync(categories, (result: Office.AsyncResult<void>) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        reject(new Error(`Failed to apply categories: ${result.error?.message ?? "unknown"}`));
        return;
      }
      resolve();
    });
   });
}

export async function getEmailContext(): Promise<EmailContext | null> {
  try {
    return await readCurrentEmail();
   } catch {
    return null;
   }
}

/** Register a handler fired when the selected/opened mail item changes. */
export function addItemChangedHandler(handler: () => void): void {
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, handler);
}

/**
 * Remove all ItemChanged handlers. The Mailbox API does not support removing a
 * single handler; since the add-in registers only one, this is equivalent.
 */
export function removeItemChangedHandler(): void {
  Office.context.mailbox.removeHandlerAsync(Office.EventType.ItemChanged);
}
