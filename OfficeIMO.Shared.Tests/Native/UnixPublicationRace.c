#define _GNU_SOURCE
#include <errno.h>
#include <fcntl.h>
#include <stddef.h>
#include <stdlib.h>
#include <string.h>
#include <sys/syscall.h>
#include <unistd.h>

// This test library intercepts only Core's native calls in the isolated publication test process.
static const char *destination;
static char *linked_staging_path;
static int mode;
static int observations;

enum probe_mode {
    EXCLUSIVE_COLLISION,
    HARD_LINK_COLLISION,
    RENAME_ONLY_MOUNT,
    RETRY_HARD_LINK_CLEANUP,
    DENY_HARD_LINK_CLEANUP
};

enum observation {
    COMPETING_FILE_CREATED = 1,
    LINK_ATTEMPTED = 2,
    CLEANUP_FAILED_ONCE = 4,
    CLEANUP_RETRIED = 8
};

int officeimo_watch_publication(const char *path, int next_mode) {
    int previous = observations;
    free(linked_staging_path);
    linked_staging_path = NULL;
    destination = path;
    mode = next_mode;
    observations = 0;
    return previous;
}

static int is_destination(const char *path) {
    return destination != NULL && strcmp(destination, path) == 0;
}

int renameat2(int source_fd, const char *source, int target_fd, const char *target, unsigned int flags) {
    if (is_destination(target)) {
        if (mode == RENAME_ONLY_MOUNT || mode == RETRY_HARD_LINK_CLEANUP || mode == DENY_HARD_LINK_CLEANUP) {
            errno = ENOSYS;
            return -1;
        }
        const unsigned char competing = 13;
        int fd = openat(target_fd, target, O_WRONLY | O_CREAT | O_EXCL, 0600);
        if (fd < 0) return -1;
        ssize_t written = write(fd, &competing, sizeof competing);
        int closed = close(fd);
        if (written != sizeof competing || closed != 0) {
            errno = EIO;
            return -1;
        }
        observations |= COMPETING_FILE_CREATED;
        if (mode == HARD_LINK_COLLISION) {
            errno = ENOSYS;
            return -1;
        }
    }
    return (int)syscall(SYS_renameat2, source_fd, source, target_fd, target, flags);
}

int link(const char *source, const char *target) {
    int watched = is_destination(target);
    if (watched) {
        observations |= LINK_ATTEMPTED;
        if (mode == RENAME_ONLY_MOUNT) {
            errno = EOPNOTSUPP;
            return -1;
        }
    }
    int result = (int)syscall(SYS_linkat, AT_FDCWD, source, AT_FDCWD, target, 0);
    if (result == 0 && watched && (mode == RETRY_HARD_LINK_CLEANUP || mode == DENY_HARD_LINK_CLEANUP)) {
        linked_staging_path = strdup(source);
    }
    return result;
}

int unlink(const char *path) {
    if (linked_staging_path != NULL && strcmp(linked_staging_path, path) == 0) {
        if (mode == DENY_HARD_LINK_CLEANUP) {
            errno = EACCES;
            return -1;
        }
        if ((observations & CLEANUP_FAILED_ONCE) == 0) {
            observations |= CLEANUP_FAILED_ONCE;
            errno = EBUSY;
            return -1;
        }
        observations |= CLEANUP_RETRIED;
    }
    return (int)syscall(SYS_unlinkat, AT_FDCWD, path, 0);
}
