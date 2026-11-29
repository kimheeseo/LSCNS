/* Continuous, low-rate UDP echo and TCP counters for an isolated two-spine lab. */
#include <arpa/inet.h>
#include <errno.h>
#include <fcntl.h>
#include <inttypes.h>
#include <linux/tcp.h>
#include <netinet/in.h>
#include <poll.h>
#include <signal.h>
#include <stdint.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <sys/socket.h>
#include <sys/wait.h>
#include <time.h>
#include <unistd.h>

#define UDP_PORT 5800
#define TCP_PORT 5801
#define PAYLOAD 1024
#define MAX_PEERS 3
#define TICK_NS 100000000LL
#define TCP_RATE_PER_TICK 8192

typedef struct {
    int64_t seq, sender, receiver;
    unsigned char padding[PAYLOAD - 3 * sizeof(int64_t)];
} Frame;

static int64_t clock_ns(void) {
    struct timespec ts;
    if (clock_gettime(CLOCK_MONOTONIC, &ts) != 0) { perror("clock_gettime"); exit(1); }
    return (int64_t)ts.tv_sec * 1000000000LL + ts.tv_nsec;
}

static void fail(const char *msg) { perror(msg); exit(1); }

static struct sockaddr_in address(const char *ip, int port) {
    struct sockaddr_in a = {.sin_family = AF_INET, .sin_port = htons(port)};
    if (!ip) a.sin_addr.s_addr = INADDR_ANY;
    else if (inet_pton(AF_INET, ip, &a.sin_addr) != 1) {
        fprintf(stderr, "Invalid IPv4 address\n"); exit(2);
    }
    return a;
}

static int bind_port(int type, int port) {
    int fd = socket(AF_INET, type, 0), one = 1;
    struct sockaddr_in a = address(NULL, port);
    if (fd < 0 || setsockopt(fd, SOL_SOCKET, SO_REUSEADDR, &one, sizeof(one)) < 0 ||
        bind(fd, (struct sockaddr *)&a, sizeof(a)) < 0) fail("bind");
    return fd;
}

static int serve(void) {
    int udp = bind_port(SOCK_DGRAM, UDP_PORT), tcp = bind_port(SOCK_STREAM, TCP_PORT);
    if (listen(tcp, 4) < 0) fail("listen");
    signal(SIGCHLD, SIG_IGN);
    puts("ready");
    fflush(stdout);
    struct pollfd fds[2] = {{udp, POLLIN, 0}, {tcp, POLLIN, 0}};
    while (poll(fds, 2, -1) > 0) {
        if (fds[0].revents & POLLIN) {
            Frame frame;
            struct sockaddr_in a;
            socklen_t length = sizeof(a);
            ssize_t got = recvfrom(udp, &frame, sizeof(frame), 0, (struct sockaddr *)&a, &length);
            if (got == sizeof(frame)) {
                frame.receiver = clock_ns();
                (void)sendto(udp, &frame, sizeof(frame), 0, (struct sockaddr *)&a, length);
            }
        }
        if (fds[1].revents & POLLIN) {
            int connection = accept(tcp, NULL, NULL);
            if (connection < 0) continue;
            if (fork() == 0) {
                char data[16384];
                close(udp);
                close(tcp);
                while (recv(connection, data, sizeof(data), 0) > 0) { }
                close(connection);
                _exit(0);
            }
            close(connection);
        }
    }
    return 1;
}

static int connect_to(const char *ip, int type, int port) {
    struct sockaddr_in a = address(ip, port);
    int fd = socket(AF_INET, type | SOCK_NONBLOCK, 0);
    if (fd < 0) fail("socket");
    if (connect(fd, (struct sockaddr *)&a, sizeof(a)) < 0 && errno != EINPROGRESS) fail("connect");
    return fd;
}

static int client(int64_t span_ms, const char *tcp_ip, int count, char **peers) {
    if (count < 1 || count > MAX_PEERS || span_ms < 200 || span_ms > 120000) return 2;
    struct pollfd fds[MAX_PEERS];
    for (int i = 0; i < count; ++i) {
        fds[i] = (struct pollfd){connect_to(peers[i], SOCK_DGRAM, UDP_PORT), POLLIN, 0};
    }
    int tcp = strcmp(tcp_ip, "-") == 0 ? -1 : connect_to(tcp_ip, SOCK_STREAM, TCP_PORT);
    int64_t started = clock_ns(), end = started + span_ms * 1000000, next = started, sequence = 0;
    printf("start,%" PRId64 "\n", started);
    while (clock_ns() < end) {
        int64_t now = clock_ns();
        if (now >= next) {
            for (int i = 0; i < count; ++i) {
                Frame frame = {.seq = sequence, .sender = clock_ns()};
                ssize_t sent = send(fds[i].fd, &frame, sizeof(frame), 0);
                printf("send,%d,%" PRId64 ",%" PRId64 ",%zd\n", i, sequence, frame.sender, sent);
            }
            if (tcp >= 0) {
                char data[TCP_RATE_PER_TICK] = {0};
                (void)send(tcp, data, sizeof(data), MSG_NOSIGNAL);
                struct tcp_info info;
                socklen_t length = sizeof(info);
                if (getsockopt(tcp, IPPROTO_TCP, TCP_INFO, &info, &length) == 0)
                    printf("tcp,%" PRId64 ",%u,%u,%u\n", clock_ns(), info.tcpi_total_retrans,
                           info.tcpi_data_segs_out, info.tcpi_state);
            }
            ++sequence;
            next += TICK_NS;
            if (next < now) next = now + TICK_NS;
        }
        int timeout = (int)((next - clock_ns()) / 1000000);
        if (poll(fds, count, timeout > 0 ? timeout : 0) < 0 && errno != EINTR) fail("poll");
        for (int i = 0; i < count; ++i) {
            Frame frame;
            while (recv(fds[i].fd, &frame, sizeof(frame), 0) == sizeof(frame))
                printf("echo,%d,%" PRId64 ",%" PRId64 ",%" PRId64 "\n",
                       i, frame.seq, clock_ns(), frame.receiver);
        }
    }
    printf("done,%" PRId64 "\n", clock_ns());
    return 0;
}

int main(int argc, char **argv) {
    if (argc == 2 && !strcmp(argv[1], "now")) {
        printf("%" PRId64 "\n", clock_ns()); return 0;
    }
    if (argc == 2 && !strcmp(argv[1], "serve")) return serve();
    if (argc >= 5 && !strcmp(argv[1], "client")) return client(strtoll(argv[2], NULL, 10), argv[3], argc - 4, argv + 4);
    fprintf(stderr, "Usage: mpo-probe now | serve | client DURATION_MS TCP_IP_OR_DASH UDP_IP...\n");
    return 2;
}
