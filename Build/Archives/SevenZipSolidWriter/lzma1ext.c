/* A fixture-only CLI over liblzma's public raw LZMA1EXT API. */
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

int main(int argc, char **argv) {
    if (argc != 10) return 2;
    int encode = strcmp(argv[1], "encode") == 0;
    if (!encode && strcmp(argv[1], "decode") != 0) return 2;
    lzma_options_lzma options;
    if (lzma_lzma_preset(&options, 6)) return 2;
    uint32_t dictionary = (uint32_t)strtoul(argv[3], NULL, 10);
    options.dict_size = dictionary < 4096 ? 4096 : dictionary;
    options.lc = (uint32_t)strtoul(argv[4], NULL, 10);
    options.lp = (uint32_t)strtoul(argv[5], NULL, 10);
    options.pb = (uint32_t)strtoul(argv[6], NULL, 10);
    options.ext_flags = strcmp(argv[2], "absent") == 0 ? 0 : LZMA_LZMA1EXT_ALLOW_EOPM;
    uint64_t expected = strtoull(argv[9], NULL, 10);
    options.ext_size_low = (uint32_t)expected;
    options.ext_size_high = (uint32_t)(expected >> 32);
    if (expected > 1024 * 1024 || dictionary > 64 * 1024 * 1024) return 2;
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
