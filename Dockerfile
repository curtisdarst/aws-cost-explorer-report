# Dockerfile - Lambda Build Environment
#
# Purpose:
#   Creates an Amazon Linux 2 build environment that matches the AWS Lambda
#   runtime. This ensures any compiled native dependencies (e.g., numpy, pandas)
#   are built for the correct OS and architecture that Lambda uses.
#
# The resulting container installs Python dependencies and packages them into
# zip files suitable for Lambda deployment (layer.zip and lambda.zip).

# Amazon Linux 2 is the same OS that Lambda functions run on.
# Using it as the base image guarantees binary compatibility for native extensions.
FROM amazonlinux:2

# amazon-linux-extras is required on Amazon Linux 2 to enable newer Python versions
# that are not available in the default yum repositories.
RUN yum install -y amazon-linux-extras && amazon-linux-extras enable python3.8

# Install Python 3.8 (matching the Lambda runtime version) and the zip utility
# (needed to create the deployment zip archives). Clean yum cache to reduce image size.
RUN yum install -y python3.8 zip && yum clean all

# Copy the src/ directory (containing lambda.py, requirements.txt, and build_package.sh)
# into /build inside the container.
COPY src /build

# Install all Python dependencies from requirements.txt into a python/ subdirectory.
# The -t flag tells pip to install into a target directory. Lambda layers require
# dependencies to be in a python/ folder so the runtime can locate them on import.
RUN pip3.8 install -r /build/requirements.txt -t /build/python/

# Set the working directory to /build so that build_package.sh can reference
# files using relative paths (e.g., ./python, lambda.py).
WORKDIR /build

# When the container runs (via docker run in build.sh), execute build_package.sh
# to create the layer.zip and lambda.zip artifacts and write them to /vol.
CMD sh build_package.sh
