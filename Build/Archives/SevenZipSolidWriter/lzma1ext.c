/* A fixture-only CLI over liblzma's public raw LZMA1EXT API. */
#include <errno.h>
#include <lzma.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

static int load(const char *path, uint8_t **data, size_t *size) {
    FILE *file = fopen(path, "rb");
    long length;
    if (file == NULL) return 0;
    if (fseek(file, 0, SEEK_END) != 0 || (length = ftell(file)) < 0 ||
            length > 1024 * 1024 || fseek(file, 0, SEEK_SET) != 0) {
        fclose(file);
        return 0;
    }
    *size = (size_t)length;
    *data = malloc(*size + 1);
    int ok = *data != NULL && fread(*data, 1, *size, file) == *size;
    fclose(file);
    return ok;
}

static int parse_unsigned(const char *text, uint64_t maximum, uint64_t *value) {
    if (*text < '0' || *text > '9') return 0;
    char *end;
    errno = 0;
    unsigned long long parsed = strtoull(text, &end, 10);
    if (errno != 0 || *end != '\0' || parsed > maximum) return 0;
    *value = (uint64_t)parsed;
    return 1;
}

int main(int argc, char **argv) {
    if (argc != 10) return 2;
    int encode = strcmp(argv[1], "encode") == 0;
    if (!encode && strcmp(argv[1], "decode") != 0) return 2;
    lzma_options_lzma options;
    if (lzma_lzma_preset(&options, 6)) return 2;
    uint64_t dictionary, lc, lp, pb, expected;
    if (!parse_unsigned(argv[3], 64 * 1024 * 1024, &dictionary) ||
            !parse_unsigned(argv[4], 4, &lc) || !parse_unsigned(argv[5], 4, &lp) ||
            !parse_unsigned(argv[6], 4, &pb) || !parse_unsigned(argv[9], 1024 * 1024, &expected)) return 2;
    options.dict_size = dictionary < 4096 ? 4096 : (uint32_t)dictionary;
    options.lc = (uint32_t)lc;
    options.lp = (uint32_t)lp;
    options.pb = (uint32_t)pb;
    options.ext_flags = strcmp(argv[2], "absent") == 0 ? 0 : LZMA_LZMA1EXT_ALLOW_EOPM;
    options.ext_size_low = (uint32_t)expected;
    options.ext_size_high = (uint32_t)(expected >> 32);
    lzma_filter filters[] = {{LZMA_FILTER_LZMA1EXT, &options}, {LZMA_VLI_UNKNOWN, NULL}};

    uint8_t *input = NULL;
    size_t input_size = 0, input_pos = 0, output_pos = 0;
    if (!load(argv[7], &input, &input_size)) { free(input); return 2; }
    size_t capacity = encode ? 2 * input_size + 1024 : (size_t)expected + 1;
    uint8_t *output = malloc(capacity);
    if (output == NULL) { free(input); return 2; }
    lzma_ret result;
    if (encode) {
        result = lzma_raw_buffer_encode(filters, NULL, input, input_size, output, &output_pos, capacity);
        if (result == LZMA_OK) input_pos = input_size;
    } else {
        result = lzma_raw_buffer_decode(filters, NULL, input, &input_pos, input_size, output, &output_pos, capacity);
    }

    printf("%s ret=%d input=%zu/%zu output=%zu\n", lzma_version_string(), result, input_pos, input_size, output_pos);
    int status = 2;
    if (!encode && (result == LZMA_OK || result == LZMA_DATA_ERROR || result == LZMA_BUF_ERROR)) {
        status = 1; // Invalid payload or an input/output extent mismatch.
    }
    if (result == LZMA_OK && input_pos == input_size && (encode || output_pos == expected)) {
        FILE *file = fopen(argv[8], "wb");
        if (file != NULL) {
            status = fwrite(output, 1, output_pos, file) == output_pos ? 0 : 2;
            if (fclose(file) != 0) status = 2;
        } else status = 2;
    }
    free(output);
    free(input);
    return status;
}
