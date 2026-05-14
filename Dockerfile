FROM amazonlinux:2023
RUN dnf install -y python3.12 python3.12-pip zip && dnf clean all
COPY src /build
RUN pip3.12 install -r /build/requirements.txt -t /build/python/
WORKDIR /build
CMD sh build_package.sh
