//! Office protection hashing adapted from ONLYOFFICE CHash::hash2 and
//! hash_iteration (core/DesktopEditor/doctrenderer/hash.cpp, fixed commit
//! 17bd0351dd86be42e98382086938e18969a4e7ab). See third_party/onlyoffice-sheet-protection.
//! This is editing protection, separate from file encryption and user ACLs.

use serde::Deserialize;
use sha2::Digest;

use crate::ComputeError;

#[derive(Clone, Copy, Deserialize)]
pub(crate) enum Algorithm {
    #[serde(rename = "MD2")]
    Md2,
    #[serde(rename = "MD4")]
    Md4,
    #[serde(rename = "MD5")]
    Md5,
    #[serde(rename = "RIPEMD-160")]
    Ripemd160,
    #[serde(rename = "SHA-1")]
    Sha1,
    #[serde(rename = "SHA-256")]
    Sha256,
    #[serde(rename = "SHA-384")]
    Sha384,
    #[serde(rename = "SHA-512")]
    Sha512,
    #[serde(rename = "WHIRLPOOL")]
    Whirlpool,
}

impl Algorithm {
    fn digest(self, bytes: &[u8], output: &mut [u8; 64]) -> usize {
        fn write<D: Digest>(bytes: &[u8], output: &mut [u8; 64]) -> usize {
            let hash = D::digest(bytes);
            output[..hash.len()].copy_from_slice(&hash);
            hash.len()
        }
        match self {
            Self::Md2 => write::<md2::Md2>(bytes, output),
            Self::Md4 => write::<md4::Md4>(bytes, output),
            Self::Md5 => write::<md5::Md5>(bytes, output),
            Self::Ripemd160 => write::<ripemd::Ripemd160>(bytes, output),
            Self::Sha1 => write::<sha1::Sha1>(bytes, output),
            Self::Sha256 => write::<sha2::Sha256>(bytes, output),
            Self::Sha384 => write::<sha2::Sha384>(bytes, output),
            Self::Sha512 => write::<sha2::Sha512>(bytes, output),
            Self::Whirlpool => write::<whirlpool::Whirlpool>(bytes, output),
        }
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct Params {
    pub algorithm: Algorithm,
    pub spin_count: u32,
    pub password_bytes: usize,
    pub salt_bytes: usize,
}

/// Fixed-size digest state. Each step is bounded so the Worker can process cancel.
pub(crate) struct OfficePassword {
    algorithm: Algorithm,
    hash: [u8; 64],
    length: usize,
    iteration: u32,
    spin_count: u32,
}

impl OfficePassword {
    pub fn new(input: &[u8], params: Params) -> Result<Self, ComputeError> {
        if params.password_bytes > 510
            || params.password_bytes % 2 != 0
            || params.salt_bytes > 256
            || params.salt_bytes == 0
            || params.spin_count > 10_000_000
            || input.len() != params.password_bytes + params.salt_bytes
        {
            return Err(ComputeError::invalid("Invalid Office password input"));
        }
        let mut hash = [0; 64];
        let length = params.algorithm.digest(input, &mut hash);
        Ok(Self {
            algorithm: params.algorithm,
            hash,
            length,
            iteration: 0,
            spin_count: params.spin_count,
        })
    }

    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        if budget == 0 || budget > 4096 {
            return Err(ComputeError::invalid("Invalid hash step budget"));
        }
        let end = self.iteration.saturating_add(budget).min(self.spin_count);
        let mut input = [0; 68];
        while self.iteration < end {
            input[..self.length].copy_from_slice(&self.hash[..self.length]);
            input[self.length..self.length + 4].copy_from_slice(&self.iteration.to_le_bytes());
            self.algorithm
                .digest(&input[..self.length + 4], &mut self.hash);
            self.iteration += 1;
        }
        Ok(self.iteration == self.spin_count)
    }

    pub fn progress(&self) -> f64 {
        if self.spin_count == 0 {
            1.0
        } else {
            f64::from(self.iteration) / f64::from(self.spin_count)
        }
    }

    pub fn result(&self) -> Result<&[u8], ComputeError> {
        if self.iteration != self.spin_count {
            return Err(ComputeError::invalid("Password hash is not finished"));
        }
        Ok(&self.hash[..self.length])
    }
}

#[cfg(test)]
mod tests {
    use super::{Algorithm, OfficePassword, Params};

    #[test]
    fn zero_spin_uses_salt_then_utf16_password() {
        let mut hash = OfficePassword::new(
            &[1, 2, 65, 0],
            Params {
                algorithm: Algorithm::Sha256,
                spin_count: 0,
                password_bytes: 2,
                salt_bytes: 2,
            },
        )
        .expect("bounded input");
        assert!(hash.step(1).expect("step"), "zero spin is already complete");
        let mut expected = [0; 64];
        Algorithm::Sha256.digest(&[1, 2, 65, 0], &mut expected);
        assert_eq!(hash.result().expect("result"), &expected[..32]);
    }

    #[test]
    fn iteration_suffix_is_little_endian_and_chunking_is_invariant() {
        let params = || Params {
            algorithm: Algorithm::Sha512,
            spin_count: 300,
            password_bytes: 2,
            salt_bytes: 2,
        };
        let mut first = OfficePassword::new(&[1, 2, 65, 0], params()).expect("input");
        let mut second = OfficePassword::new(&[1, 2, 65, 0], params()).expect("input");
        assert!(first.result().is_err(), "unfinished results are rejected");
        while !first.step(1).expect("single step") {}
        assert!(second.step(300).expect("batch"), "all iterations complete");
        assert_eq!(
            first.result().expect("first"),
            second.result().expect("second")
        );
        // Independently generated with Python hashlib/OpenSSL, including an
        // iteration greater than 255 to exercise the LE suffix's second byte.
        let expected = "ba47c2e91e83f647f424b4a6eb7fba1df4e274bd22f2fab2241928a0e35936cf48af15923474a5036cb53635282ef28165182b8b9cd19212f9d0f1834344c0d7";
        let actual: String = first
            .result()
            .expect("result")
            .iter()
            .map(|byte| format!("{byte:02x}"))
            .collect();
        assert_eq!(actual, expected);
    }
}
