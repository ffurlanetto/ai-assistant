export interface EmailContext {
  subject: string;
  body: string;
  from: string;
}

export async function readCurrentEmail(): Promise<EmailContext> {
  const item = Office.context.mailbox.item;

  const body = await new Promise<string>((resolve, reject) => {
    item.body.getAsync(Office.CoercionType.Text, (result: { status: string; value?: string; error?: { message: string } }) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        reject(new Error(`Failed to read email body: ${result.error?.message ?? 'unknown'}`));
        return;
      }
      resolve(result.value ?? '');
    });
  });

  const subject = await new Promise<string>((resolve, reject) => {
    item.subject.getAsync((result: { status: string; value?: string; error?: { message: string } }) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        reject(new Error(`Failed to read email subject: ${result.error?.message ?? 'unknown'}`));
        return;
      }
      resolve(result.value ?? '');
    });
  });

  const from: string =
    (item.from as { emailAddress?: string } | undefined)?.emailAddress ??
    (item.sender as { emailAddress?: string } | undefined)?.emailAddress ??
    '';

  return { subject, body, from };
}

export async function insertReplyBody(text: string): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.item.body.setAsync(
      text,
      { coercionType: Office.CoercionType.Text },
      (result: { status: string; error?: { message: string } }) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(`Failed to insert reply: ${result.error?.message ?? 'unknown'}`));
          return;
        }
        resolve();
      }
    );
  });
}

export async function applyCategories(categories: string[]): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.item.categories.addAsync(
      categories,
      (result: { status: string; error?: { message: string } }) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(`Failed to apply categories: ${result.error?.message ?? 'unknown'}`));
          return;
        }
        resolve();
      }
    );
  });
}
