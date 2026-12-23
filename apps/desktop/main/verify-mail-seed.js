// The folder of the seeded messages, opened by the check that reads them.
//
// The Mail window opens on the Inbox, or, when an account has none, on the
// folder holding the most mail, as a person wants. The seed is an imported
// archive with no Inbox, so a check that only waited for "the messages" read
// whatever folder the window chose: once another check in the same run had made
// an Inbox, sixteen checks read that one message and failed (B117, B167).

/** A message only the seed holds (seed-mail.js), and that no check moves. */
const SEEDED = 'Invitation: Quarterly numbers';

/**
 * Open the folder that holds the seeded messages in a Mail window, and wait
 * until the window lists them. Answers { accountId, folder }.
 *
 * @param {(code: string) => Promise<any>} js runs code in the window's page
 * @param {(condition: () => any, what: string, ms: number) => Promise<any>} until
 */
export async function openSeeded(js, until) {
  let at = null;
  await until(async () => {
    at = await js(`(async () => {
      const mail = window.rutbaOffice.mail;
      for (const { id } of await mail.accounts({})) for (const { path } of await mail.folders({ accountId: id })) {
        const { rows } = await mail.messages({ accountId: id, folder: path, limit: 500 });
        if (rows.some((r) => r.subject === ${JSON.stringify(SEEDED)})) return { accountId: id, folder: path };
      }
      return null;
    })()`);
    return Boolean(at);
  }, 'the folder of the seeded messages', 15000);
  await until(() => js(`(() => {
    const item = [...document.querySelectorAll('.ml-drop[data-folder]')].find((d) => d.dataset.folder === ${JSON.stringify(at.folder)})?.querySelector('.rw-item, button');
    if (!item) return false;
    item.click();
    return true;
  })()`), `the folder ${at.folder} in the sidebar`, 15000);
  await until(() => js(`[...document.querySelectorAll('.ml-row')].some((r) => r.textContent.includes(${JSON.stringify(SEEDED)}))`), 'the seeded messages to list', 15000);
  return at;
}
