// Crate internal macros.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

// Write a warning to stderr or, with the "log" feature enabled, to the `log`
// crate.
macro_rules! warn_or_log {
    ($($arg:tt)+) => {{
        #[cfg(not(feature = "log"))]
        eprintln!($($arg)+);

        #[cfg(feature = "log")]
        log::warn!($($arg)+);
    }};
}
