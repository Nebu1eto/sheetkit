#![no_main]

use libfuzzer_sys::fuzz_target;

#[path = "../../security/fuzz_package.rs"]
mod fuzz_package;

fuzz_target!(|data: &[u8]| {
    let profile = fuzz_package::profile(true);
    let mut trace = fuzz_package::Trace::new(false);
    fuzz_package::run("package_api", data, &profile, &mut trace);
});
