#!/bin/bash
#
# build_package.sh - Package Lambda Layer and Code Inside Docker Container
#
# Purpose:
#   Creates the zip artifacts for Lambda deployment. This script runs INSIDE
#   the Docker container (invoked by the Dockerfile CMD), not directly on the host.
#
# Context:
#   - The Dockerfile installs Python dependencies into /build/python/
#   - The Dockerfile copies src/ (including lambda.py) into /build/
#   - WORKDIR is set to /build when this script executes
#   - /vol is mapped to the host's bin/ directory via the Docker volume mount
#     defined in build.sh (docker run -v ${PWD}/bin:/vol)
#
# What it produces:
#   - /vol/layer.zip  : Contains the python/ directory with all pip-installed
#                        dependencies. Lambda layers require this exact directory
#                        structure (python/) so the runtime can find the packages.
#   - /vol/lambda.zip : Contains only the Lambda handler code (lambda.py).
#                        This is deployed as the function code, separate from the layer.
#

# Remove any previous zip files to ensure a clean build
rm /vol/layer.zip
rm /vol/lambda.zip

# Package the Lambda layer: zip up the python/ directory containing all dependencies.
# Lambda layers must have dependencies in a python/ subdirectory so that the
# Lambda runtime automatically adds them to the Python import path.
zip -r /vol/layer.zip ./python

# Package the Lambda function code: zip up only lambda.py (the handler).
# Keeping the function code separate from the layer means you can update the
# handler without re-uploading all the dependencies.
zip -r /vol/lambda.zip lambda.py
