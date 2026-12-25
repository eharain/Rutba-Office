// Where a file is, as a person reads it. Online a path is the server's own
// name for the file and says nothing to anyone, so its name stands for it.

const contract = globalThis.rutbaOffice?.__contract;
export const online = contract?.place === 'online';

/** Whether a call works where this window is. Asked before a box is filled in whose last step would be refused. */
export const worksHere = (group, name) => !online || Boolean(contract.methods?.[group]?.includes(name));

export const shownPath = (path) => (online && path ? String(path).split('/').pop() : path);

/** The folder a file is in; online there is one place, so nothing. */
export const folderOf = (path) => (online ? '' : String(path).replace(/[\\/][^\\/]*$/, ''));
