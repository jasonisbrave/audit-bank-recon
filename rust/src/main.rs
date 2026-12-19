fn main() {
    if let Err(error) = bank_recon::rpc::serve() {
        eprintln!("bank-recon stdio error: {error}");
        std::process::exit(1);
    }
}
