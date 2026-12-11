FROM ubuntu:22.04

ENV DEBIAN_FRONTEND=noninteractive

RUN apt-get update && apt-get install -y --no-install-recommends \
    openjdk-11-jdk \
    openssh-server \
    openssh-client \
    iputils-ping \
    iproute2 \
    curl \
    wget \
    python3 \
    python3-pip \
    procps \
    sudo \
    ca-certificates \
    fonts-dejavu-core \
    && rm -rf /var/lib/apt/lists/*

RUN pip3 install --no-cache-dir pyspark==3.5.3 pandas numpy matplotlib pillow

RUN ln -sf /usr/lib/jvm/java-11-openjdk-amd64/bin/jps /usr/local/bin/jps

# Copy Apache Spark 3.5.3 from official Docker image
COPY --from=apache/spark:3.5.3 /opt/spark /opt/spark

RUN useradd -m -s /bin/bash sparkuser \
    && echo "sparkuser:sparkuser" | chpasswd \
    && usermod -aG sudo sparkuser \
    && echo "sparkuser ALL=(ALL) NOPASSWD:ALL" > /etc/sudoers.d/sparkuser \
    && chmod 0440 /etc/sudoers.d/sparkuser

RUN mkdir -p /opt/spark/conf /opt/spark/data /opt/spark/logs \
    && printf 'export JAVA_HOME=/usr/lib/jvm/java-11-openjdk-amd64\nexport SPARK_MASTER_HOST=172.30.0.10\nexport SPARK_MASTER_PORT=7077\nexport SPARK_WORKER_CORES=2\nexport SPARK_WORKER_MEMORY=2560m\nexport PYSPARK_PYTHON=python3\n' > /opt/spark/conf/spark-env.sh \
    && printf '172.30.0.11\n172.30.0.12\n' > /opt/spark/conf/workers

RUN printf 'export JAVA_HOME=/usr/lib/jvm/java-11-openjdk-amd64\nexport SPARK_HOME=/opt/spark\nexport PYSPARK_PYTHON=python3\nexport PATH=$PATH:$JAVA_HOME/bin:$SPARK_HOME/bin:$SPARK_HOME/sbin\n' > /etc/profile.d/spark_env.sh \
    && cat /etc/profile.d/spark_env.sh >> /home/sparkuser/.bashrc

RUN mkdir -p /var/run/sshd /home/sparkuser/.ssh \
    && ssh-keygen -t rsa -P "" -f /home/sparkuser/.ssh/id_rsa \
    && cat /home/sparkuser/.ssh/id_rsa.pub >> /home/sparkuser/.ssh/authorized_keys \
    && printf "Host *\n  StrictHostKeyChecking no\n  UserKnownHostsFile=/dev/null\n  LogLevel ERROR\n" > /home/sparkuser/.ssh/config \
    && chmod 700 /home/sparkuser/.ssh \
    && chmod 600 /home/sparkuser/.ssh/authorized_keys /home/sparkuser/.ssh/config /home/sparkuser/.ssh/id_rsa

RUN chown -R sparkuser:sparkuser /opt/spark /home/sparkuser

COPY entrypoint.sh /usr/local/bin/entrypoint.sh
RUN chmod +x /usr/local/bin/entrypoint.sh

EXPOSE 22 8080 8081 7077 4040

ENTRYPOINT ["/usr/local/bin/entrypoint.sh"]
