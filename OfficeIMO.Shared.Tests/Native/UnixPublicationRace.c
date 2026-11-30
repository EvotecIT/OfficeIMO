#define _GNU_SOURCE
#include <errno.h>
#include <fcntl.h>
#include <stddef.h>
#include <string.h>
#include <sys/syscall.h>
#include <unistd.h>

// This test library intercepts only Core's native calls in the isolated publication test process.
static const char *destination;
static int force_hard_link;
static int observations;

int officeimo_watch_publication(const char *path, int force_fallback) {
    int previous = observations;
    destination = path;
    force_hard_link = force_fallback;
    observations = 0;
    return previous;
}

static int is_destination(const char *path) {
    return destination != NULL && strcmp(destination, path) == 0;
}

int renameat2(int source_fd, const char *source, int target_fd, const char *target, unsigned int flags) {
    if (is_destination(target)) {
        const unsigned char competing = 13;
        int fd = openat(target_fd, target, O_WRONLY | O_CREAT | O_EXCL, 0600);
        if (fd < 0) return -1;
        ssize_t written = write(fd, &competing, sizeof competing);
        int closed = close(fd);
        if (written != sizeof competing || closed != 0) {
            errno = EIO;
            return -1;
        }
        observations |= 1;
        if (force_hard_link) {
            errno = ENOSYS;
            return -1;
        }
    }
    return (int)syscall(SYS_renameat2, source_fd, source, target_fd, target, flags);
}

int link(const char *source, const char *target) {
    if (is_destination(target)) observations |= 2;
    return (int)syscall(SYS_linkat, AT_FDCWD, source, AT_FDCWD, target, 0);
}
