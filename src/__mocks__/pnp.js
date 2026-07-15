// Stub for @pnp/sp (and its side-effect subpath imports) under Jest.
// The pure mappers under test don't touch PnPjs; the class methods that do
// are exercised via the hosted workbench (Task 12), not unit tests.
module.exports = {
  spfi: () => ({ using: () => ({}) }),
  SPFx: () => ({})
};
