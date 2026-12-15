# Making a release of STDF-Viewer-NG

A release is started by pushing a tag. The tag is also the version: nothing in the
repository carries a version number to bump.

1. **Merge.** Get the change onto `main` through a pull request with a green
   "Quality gates".
2. **Tag** a commit on `main` with `v` and three numbers: `git tag v4.1.0 <commit>`
3. **Push the tag to NG only:** `git push ng v4.1.0`
   (a tag pushed to the fork would start a release there).
4. **Watch.** `gh run list --repo falbany/STDF-Viewer-NG --workflow release.yml --limit 1`,
   then `gh run watch <id>`. If the `macos-15` leg ends "cancelled" after about a quarter
   of an hour, GitHub had no free Mac arm machine: re-run the failed jobs
   (`gh run rerun <id> --failed`; if that does not pick up the cancelled leg, re-run all
   jobs with `gh run rerun <id>`), at most three times in one sitting, and repeat later if
   it still gets none. The release is prepared only once all four installers are in.
5. **Look, then publish.** The run leaves a **draft** release at
   https://github.com/falbany/STDF-Viewer-NG/releases with four installers and
   `checksums.txt`. Try the installer for your own machine, edit the notes, and click
   **Publish**. A draft is invisible to everyone else, and the app's "Check For Updates"
   ignores it.

After any merge into `main`, bring the fork's `dev` level with it:

```shell
git switch dev && git pull --ff-only ng main && git push origin dev
```
