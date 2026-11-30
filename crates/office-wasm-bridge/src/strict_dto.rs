//! Enumerate control-object fields so Serde's deny_unknown_fields also applies
//! to browser DTOs. serde-wasm-bindgen's struct fast path reads known keys only.

use serde::de::{self, DeserializeSeed, EnumAccess, MapAccess, SeqAccess, VariantAccess, Visitor};

pub(crate) struct StrictDeserializer<D>(pub D);
struct StrictVisitor<V>(V);
struct StrictSeed<S>(S);
struct StrictMap<M>(M);
struct StrictSeq<S>(S);
struct StrictEnum<E>(E);
struct StrictVariant<V>(V);

impl<'de, S: DeserializeSeed<'de>> DeserializeSeed<'de> for StrictSeed<S> {
    type Value = S::Value;
    fn deserialize<D: de::Deserializer<'de>>(
        self,
        deserializer: D,
    ) -> Result<Self::Value, D::Error> {
        self.0.deserialize(StrictDeserializer(deserializer))
    }
}

macro_rules! scalar_visits {
    ($($method:ident($value:ident: $ty:ty)),* $(,)?) => {$(
        fn $method<E: de::Error>(self, $value: $ty) -> Result<Self::Value, E> {
            self.0.$method($value)
        }
    )*};
}

impl<'de, V: Visitor<'de>> Visitor<'de> for StrictVisitor<V> {
    type Value = V::Value;
    fn expecting(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        self.0.expecting(formatter)
    }
    scalar_visits! {
        visit_bool(value: bool), visit_i8(value: i8), visit_i16(value: i16),
        visit_i32(value: i32), visit_i64(value: i64), visit_i128(value: i128),
        visit_u8(value: u8), visit_u16(value: u16), visit_u32(value: u32),
        visit_u64(value: u64), visit_u128(value: u128), visit_f32(value: f32),
        visit_f64(value: f64), visit_char(value: char), visit_str(value: &str),
        visit_borrowed_str(value: &'de str), visit_string(value: String),
        visit_bytes(value: &[u8]), visit_borrowed_bytes(value: &'de [u8]),
        visit_byte_buf(value: Vec<u8>),
    }
    fn visit_none<E: de::Error>(self) -> Result<Self::Value, E> {
        self.0.visit_none()
    }
    fn visit_unit<E: de::Error>(self) -> Result<Self::Value, E> {
        self.0.visit_unit()
    }
    fn visit_some<D: de::Deserializer<'de>>(self, value: D) -> Result<Self::Value, D::Error> {
        self.0.visit_some(StrictDeserializer(value))
    }
    fn visit_newtype_struct<D: de::Deserializer<'de>>(
        self,
        value: D,
    ) -> Result<Self::Value, D::Error> {
        self.0.visit_newtype_struct(StrictDeserializer(value))
    }
    fn visit_seq<A: SeqAccess<'de>>(self, value: A) -> Result<Self::Value, A::Error> {
        self.0.visit_seq(StrictSeq(value))
    }
    fn visit_map<A: MapAccess<'de>>(self, value: A) -> Result<Self::Value, A::Error> {
        self.0.visit_map(StrictMap(value))
    }
    fn visit_enum<A: EnumAccess<'de>>(self, value: A) -> Result<Self::Value, A::Error> {
        self.0.visit_enum(StrictEnum(value))
    }
}

impl<'de, M: MapAccess<'de>> MapAccess<'de> for StrictMap<M> {
    type Error = M::Error;
    fn next_key_seed<K: DeserializeSeed<'de>>(
        &mut self,
        seed: K,
    ) -> Result<Option<K::Value>, Self::Error> {
        self.0.next_key_seed(StrictSeed(seed))
    }
    fn next_value_seed<V: DeserializeSeed<'de>>(
        &mut self,
        seed: V,
    ) -> Result<V::Value, Self::Error> {
        self.0.next_value_seed(StrictSeed(seed))
    }
    fn size_hint(&self) -> Option<usize> {
        self.0.size_hint()
    }
}
impl<'de, S: SeqAccess<'de>> SeqAccess<'de> for StrictSeq<S> {
    type Error = S::Error;
    fn next_element_seed<T: DeserializeSeed<'de>>(
        &mut self,
        seed: T,
    ) -> Result<Option<T::Value>, Self::Error> {
        self.0.next_element_seed(StrictSeed(seed))
    }
    fn size_hint(&self) -> Option<usize> {
        self.0.size_hint()
    }
}
impl<'de, E: EnumAccess<'de>> EnumAccess<'de> for StrictEnum<E> {
    type Error = E::Error;
    type Variant = StrictVariant<E::Variant>;
    fn variant_seed<V: DeserializeSeed<'de>>(
        self,
        seed: V,
    ) -> Result<(V::Value, Self::Variant), Self::Error> {
        self.0
            .variant_seed(StrictSeed(seed))
            .map(|(value, variant)| (value, StrictVariant(variant)))
    }
}
impl<'de, V: VariantAccess<'de>> VariantAccess<'de> for StrictVariant<V> {
    type Error = V::Error;
    fn unit_variant(self) -> Result<(), Self::Error> {
        self.0.unit_variant()
    }
    fn newtype_variant_seed<S: DeserializeSeed<'de>>(
        self,
        seed: S,
    ) -> Result<S::Value, Self::Error> {
        self.0.newtype_variant_seed(StrictSeed(seed))
    }
    fn tuple_variant<T: Visitor<'de>>(
        self,
        length: usize,
        visitor: T,
    ) -> Result<T::Value, Self::Error> {
        self.0.tuple_variant(length, StrictVisitor(visitor))
    }
    fn struct_variant<T: Visitor<'de>>(
        self,
        fields: &'static [&'static str],
        visitor: T,
    ) -> Result<T::Value, Self::Error> {
        self.0.struct_variant(fields, StrictVisitor(visitor))
    }
}

macro_rules! delegate {
    ($($method:ident $(($($argument:ident: $ty:ty),*))?),* $(,)?) => {$(
        fn $method<V: Visitor<'de>>(self, $($($argument: $ty,)*)? visitor: V) -> Result<V::Value, Self::Error> {
            self.0.$method($($($argument,)*)? StrictVisitor(visitor))
        }
    )*};
}

impl<'de, D: de::Deserializer<'de>> de::Deserializer<'de> for StrictDeserializer<D> {
    type Error = D::Error;
    delegate! {
        deserialize_any, deserialize_bool, deserialize_i8, deserialize_i16, deserialize_i32,
        deserialize_i64, deserialize_i128, deserialize_u8, deserialize_u16, deserialize_u32,
        deserialize_u64, deserialize_u128, deserialize_f32, deserialize_f64, deserialize_char,
        deserialize_str, deserialize_string, deserialize_bytes, deserialize_byte_buf,
        deserialize_option, deserialize_unit, deserialize_seq, deserialize_map,
        deserialize_identifier, deserialize_ignored_any,
        deserialize_unit_struct(name: &'static str),
        deserialize_newtype_struct(name: &'static str),
        deserialize_tuple(length: usize),
        deserialize_tuple_struct(name: &'static str, length: usize),
        deserialize_enum(name: &'static str, variants: &'static [&'static str]),
    }
    fn deserialize_struct<V: Visitor<'de>>(
        self,
        _name: &'static str,
        _fields: &'static [&'static str],
        visitor: V,
    ) -> Result<V::Value, Self::Error> {
        self.0.deserialize_map(StrictVisitor(visitor))
    }
    fn is_human_readable(&self) -> bool {
        self.0.is_human_readable()
    }
}
