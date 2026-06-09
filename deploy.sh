#!/bin/bash
#
# deploy.sh - Deploy the Cost Explorer Report Lambda to AWS
#
# Purpose:
#   Deploys the Lambda function and all supporting AWS resources (IAM role,
#   Lambda layer, CloudWatch scheduled event) using SAM/CloudFormation.
#
# Prerequisites:
#   - AWS CLI installed and configured with appropriate credentials
#   - An S3 bucket must already exist (used for storing deployment artifacts and reports)
#   - If using SES email, the sender address must be verified in your AWS account
#
# Deployment flow:
#   1. Set configuration variables (region, bucket, email settings, etc.)
#   2. If bin/lambda.zip does not exist, download pre-built artifacts from S3
#   3. Add the latest lambda.py into the lambda.zip package
#   4. Package the SAM template (uploads artifacts to S3, produces processed template)
#   5. Deploy the CloudFormation stack (creates/updates all AWS resources)
#

# AWS region to deploy into. us-east-1 is recommended because the Cost Explorer
# API endpoint is in us-east-1, and SES is commonly configured there.
export AWS_DEFAULT_REGION=us-east-1 

# S3 bucket for storing deployment artifacts (zip files) and the generated report.
# Must exist in the same region as AWS_DEFAULT_REGION. Replace with your bucket name.
export BUCKET=CHANGEME_THIS_IS_NOT_A_VALID_S3_BUCKET

# Comma-separated list of recipient email addresses for the cost report.
# Note: This becomes the Lambda's SES_SEND environment variable (mapped through
# the SAM template parameter "SESSendTo").
export SES_TO=email@test.com,email2@test.com

# Sender email address. Must be verified in SES (or SES must be out of sandbox mode).
export SES_FROM=email@test.com

# AWS region where SES is configured. Often us-east-1, but can differ per account.
export SES_REGION=us-east-1

# Comma-separated list of Cost Allocation Tags to include in the report.
# These tags must first be activated in the AWS Billing console under Cost Allocation Tags.
export COST_TAGS=CostGroup

# Whether to include partial data for the current (incomplete) month.
# Set to "true" if you run reports weekly/daily; "false" for monthly runs.
export CURRENT_MONTH=false

# Day of the month when the Lambda is triggered by CloudWatch Events.
# Default 6 gives a few days for AWS billing data to finalize.
# Use 12 if you want to capture refunds and finalized Enterprise Support charges.
export DAY_MONTH=6

# Fallback: If bin/lambda.zip does not exist (i.e., build.sh was not run),
# download pre-built zip artifacts from a public S3 bucket so you can deploy
# without needing Docker installed locally.
if [ ! -f bin/lambda.zip ]; then
    echo "lambda.zip not found! Downloading one we prepared earlier"
    # Download pre-built Lambda function code
    curl -L https://aws-cost-explorer-report-release.s3.amazonaws.com/lambda.zip --create-dirs -o bin/lambda.zip
    # Download pre-built Lambda layer (Python dependencies)
    curl -L https://aws-cost-explorer-report-release.s3.amazonaws.com/layer.zip --create-dirs -o bin/layer.zip
fi

# Add the latest lambda.py source into the existing lambda.zip.
# The -ur flag updates existing files and adds new ones. This ensures any local
# code changes are included even if using a previously downloaded zip.
cd src
zip -ur ../bin/lambda.zip lambda.py
cd ..

# Package the SAM template: uploads local artifacts (layer.zip, lambda.zip) to S3
# and outputs a new template file (deploy.sam.yaml) with S3 URIs replacing local paths.
# --s3-prefix: All uploaded artifacts are stored under this key prefix in the bucket.
aws cloudformation package \
   --template-file src/sam.yaml \
   --output-template-file deploy.sam.yaml \
   --s3-bucket $BUCKET \
   --s3-prefix aws-cost-explorer-report-builds

# Deploy the CloudFormation stack: creates or updates all AWS resources defined in
# the processed template (Lambda function, layer, IAM role, scheduled event).
# --capabilities CAPABILITY_IAM: Required because the template creates an IAM role.
# --parameter-overrides: Passes configuration values to the template's Parameters section.
aws cloudformation deploy \
  --template-file deploy.sam.yaml \
  --stack-name aws-cost-explorer-report \
  --capabilities CAPABILITY_IAM \
  --parameter-overrides SESSendFrom=$SES_FROM S3Bucket=$BUCKET \
  SESSendTo=$SES_TO SESRegion=$SES_REGION \
  AccountLabel=Email ListOfCostTags=$COST_TAGS CurrentMonth=$CURRENT_MONTH \
  DayOfMonth=$DAY_MONTH
