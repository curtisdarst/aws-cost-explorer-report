#!/bin/bash
#
# build.sh - Build Lambda Layer and Code Packages
#
# Purpose:
#   Builds the AWS Lambda deployment artifacts (layer and code) by running the
#   build process inside a Docker container that matches the Lambda runtime
#   environment (Amazon Linux 2 with Python 3.8).
#
# Prerequisites:
#   - Docker must be installed and running on the host machine
#
# What it produces:
#   - bin/layer.zip  : Lambda layer containing all Python dependencies (pandas, numpy, etc.)
#   - bin/lambda.zip : Lambda function code (lambda.py)
#
# How it fits in the deployment workflow:
#   Run this script before deploy.sh if you want to build fresh dependencies
#   from requirements.txt. If you skip this step, deploy.sh will download
#   pre-built artifacts from S3 instead.
#

# Build the Docker image using the project Dockerfile.
# This creates a container image named "ce-report-build" with Amazon Linux 2,
# Python 3.8, and all pip dependencies pre-installed.
docker build -t ce-report-build .

# Run the container to produce the zip artifacts.
# --rm: Automatically remove the container when it exits (cleanup).
# -v ${PWD}/bin:/vol: Mounts the local bin/ directory into the container at /vol,
#   so the zip files created inside the container appear on the host filesystem.
# The container's CMD (build_package.sh) will write layer.zip and lambda.zip to /vol.
docker run --rm -v ${PWD}/bin:/vol ce-report-build
