// Where a file is, as a person reads it. Online a path is the server's own
// name for the file and says nothing to anyone, so its name stands for it.

const online = globalThis.rutbaOffice?.__contract?.place === 'online';

export const shownPath = (path) => (online && path ? String(path).split('/').pop() : path);

/** The folder a file is in; online there is one place, so nothing. */
export const folderOf = (path) => (online ? '' : String(path).replace(/[\\/][^\\/]*$/, ''));
