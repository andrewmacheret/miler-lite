# miler-lite

[![Deploy to S3](https://github.com/andrewmacheret/miler-lite/actions/workflows/deploy.yml/badge.svg)](https://github.com/andrewmacheret/miler-lite/actions/workflows/deploy.yml) [![Canary](https://github.com/andrewmacheret/miler-lite/actions/workflows/canary.yml/badge.svg)](https://github.com/andrewmacheret/miler-lite/actions/workflows/canary.yml) [![License](https://img.shields.io/badge/license-MIT-lightgray.svg)](https://github.com/andrewmacheret/miler-lite/blob/master/LICENSE.md)

A daily mileage tracker that reads and writes a Google Sheet with the Sheets API.

See it running at [https://andrewmacheret.com/projects/miler-lite/](https://andrewmacheret.com/projects/miler-lite/).

Miler Lite shares Goalie's [privacy policy](https://andrewmacheret.com/projects/goalie/privacy.html) and [terms of service](https://andrewmacheret.com/projects/goalie/terms.html).

## Deploy

Pushing to `master` runs [GitHub Actions](.github/workflows/deploy.yml), which syncs `www/` to `s3://andrewmacheret.com/projects/miler-lite` and clears the CloudFront cache. It signs in to AWS with GitHub OIDC using the role in the `AWS_ROLE_ARN` repo variable, and reads the CloudFront distribution ID from the `CLOUDFRONT_DISTRIBUTION_ID` repo variable.

## Run your own copy

Follow the [shared steps](https://github.com/andrewmacheret/andrewmacheret.com#running-your-own-copy-of-a-project) for hosting and the deploy workflow. Google sign-in needs your own Google Cloud project, set up the same way as [Goalie's](https://github.com/andrewmacheret/goalie#run-your-own-copy). Put its client ID, project number and API key at the top of `www/index.js`, and point the About, Privacy and Terms links in `www/index.html` at your own pages.
