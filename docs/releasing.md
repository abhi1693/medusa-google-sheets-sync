# Prepare and publish a release

1. Set the intended version in the manifest and lockfile. Add notes in `docs/releases/<version>.md`. Push the reviewed commit to `master` and check CI on that exact commit.
2. Dispatch **Prepare release** (`release.yml`) from `master` with the numeric version, for example `0.0.1`. It reruns the plugin checks, packs the source, attests the archive, and creates a GitHub draft containing the npm tarball, `SHA256SUMS` and `provenance.json`. Review the draft and verified archive before publication.
3. For the first npm release, establish npm publishing access for the package and configure its GitHub Actions trusted publisher for owner `abhi1693`, repository `medusa-google-sheets-sync`, workflow `publish.yml` and environment `npm-publish`. Use the same environment name in both services. [npm trusted publishing](https://docs.npmjs.com/trusted-publishers/)
4. When the maintainer publishes the GitHub draft, **Publish to npm** verifies the release tag, source, checksums and attestation, then submits the prepared archive. Complete any npm approval required by the account and verify the registry serves the expected version and bytes. To resume a previously published tag, dispatch **Publish to npm** from `master` with that tag.

The repository lockfile pins patched versions of the Medusa development dependencies for routing, translations, file discovery, schema validation and queue IDs. npm applies these overrides at the project root. A consuming store controls its own dependency tree.

Both workflows use the [shared npm release tooling](https://github.com/abhi1693/actions). The preparation workflow requires GitHub-hosted Actions for its provenance attestation.
