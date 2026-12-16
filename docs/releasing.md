# Releasing (maintainer only)

## Once: create the package on npm

1. Create an account on [npmjs.com](https://www.npmjs.com/signup) and turn on two-factor authentication.
2. Run `npm login`, then `npm publish` in this folder. This runs all checks first.
3. On npmjs.com, open the package and choose **Settings**. Under **Trusted Publisher**, choose GitHub Actions and enter:

   | Field | Value |
   | --- | --- |
   | Organization or user | `gyan-sharma` |
   | Repository | `PPTForge` |
   | Workflow filename | `publish.yml` |
   | Environment name | leave empty |
   | Allowed actions | only `npm stage publish` |

   npm removes this setting if it is not used within 2 days, so do this shortly before the next release.
4. Under **Publishing access**, choose **Require two-factor authentication and disallow tokens**.

## Every release

1. Change the version with `npm version minor --no-git-tag-version` (or `patch`, or `major` if existing code has to change). Give [CHANGELOG.md](../CHANGELOG.md) a heading for that version, and merge both.
2. Create a [release](https://github.com/gyan-sharma/pptforge/releases/new) on GitHub, with the tag `v` followed by the version, such as `v1.1.0`. Use the part of the changelog for that version as its text.
3. [`publish.yml`](../.github/workflows/publish.yml) runs all checks and sends the package to npm. Nobody can install it yet.
4. Look at it under **Staged Packages** on npmjs.com, and approve it with your second factor.

5. Update the Homebrew formula in [gyan-sharma/homebrew-tap](https://github.com/gyan-sharma/homebrew-tap): in `Formula/pptforge.rb`, set the version in `url`, and `sha256` to the output of `curl -sL https://registry.npmjs.org/pptforge/-/pptforge-<version>.tgz | shasum -a 256`. Check it with `brew reinstall gyan-sharma/tap/pptforge && brew test gyan-sharma/tap/pptforge`.

More about this: [trusted publishing](https://docs.npmjs.com/trusted-publishers) and [staged publishing](https://docs.npmjs.com/staged-publishing).
