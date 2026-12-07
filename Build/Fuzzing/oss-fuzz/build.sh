#!/bin/bash -eu
# OSS-Fuzz build: one fuzzer per OfficeIMO.Fuzzing target, each a wrapper that starts libfuzzer-dotnet on the
# self-contained harness. The runner image has no .NET runtime, so the harness is published self-contained.

harness="$OUT/officeimo"
dotnet publish Sources/OfficeIMO.Fuzzing/OfficeIMO.Fuzzing.csproj -c Release -r linux-x64 --self-contained \
  -o "$harness" -m:2

# Instrument the OfficeIMO engines, not the harness or third-party assemblies.
dotnet tool install SharpFuzz.CommandLine --version 2.3.0 --tool-path "$SRC/sharpfuzz"
for dll in "$harness"/OfficeIMO.*.dll; do
  case "$dll" in
    */OfficeIMO.Fuzzing.dll) ;;
    *) "$SRC/sharpfuzz/sharpfuzz" "$dll" ;;
  esac
done

# The driver is plain libFuzzer; the managed code is not compiled with sanitizers.
clang -fsanitize=fuzzer "$SRC/libfuzzer-dotnet/libfuzzer-dotnet.cc" -o "$OUT/libfuzzer-dotnet"

seeds="$WORK/seeds"
"$harness/OfficeIMO.Fuzzing" corpus all "$SRC/officeimo" "$seeds"

for target in $("$harness/OfficeIMO.Fuzzing" list | awk '{print $1}'); do
  name="officeimo_${target//-/_}"
  # libfuzzer-dotnet passes a single argument to the target process.
  cat > "$harness/run_$target.sh" <<SCRIPT
#!/bin/sh
exec "\$(dirname "\$0")/OfficeIMO.Fuzzing" "libfuzzer:$target"
SCRIPT
  chmod +x "$harness/run_$target.sh"
  cat > "$OUT/$name" <<SCRIPT
#!/bin/sh
# LLVMFuzzerTestOneInput for fuzzer detection.
this_dir=\$(dirname "\$0")
exec "\$this_dir/libfuzzer-dotnet" --target_path="\$this_dir/officeimo/run_$target.sh" "\$@"
SCRIPT
  chmod +x "$OUT/$name"
  if [ -d "$seeds/$target" ] && [ -n "$(ls -A "$seeds/$target")" ]; then
    (cd "$seeds/$target" && zip -q -r "$OUT/${name}_seed_corpus.zip" .)
  fi
done
