use docu::{
    DocumentEmulationOptions, VbaExecutionSource, prepare_module_pcode_artifacts,
    render_document_emulation_bytes_output,
};

#[test]
fn dvb_data_extractor_decodes_and_emulates_both_indexed_object_stores() {
    let hash = "dad6325e53197ebc6702c62ef00a90a55a1ce9a9df510c9a06e5750eb63c903f";
    let case = super::load_case(super::public_root().join(hash), hash.into());
    let raw = super::read_sample_bytes(&case);
    let projects =
        docu_core::vba::extract_vba_projects_bytes_with_options(hash, &raw, &Default::default())
            .unwrap();
    let project = &projects[0];
    let module = project
        .modules
        .iter()
        .find(|module| module.name == "DataExtractor")
        .unwrap();
    let pcode = module.pcode.as_ref().unwrap();
    for offset in [0x2a3d, 0x2a4d] {
        assert_eq!(
            &pcode.compiled_bytes[offset..offset + 6],
            &[0x32, 0, 2, 4, 1, 0]
        );
    }
    let prepared = prepare_module_pcode_artifacts(project, module, pcode, None).unwrap();
    prepared.validate_decoding().unwrap();
    assert_eq!(
        prepared
            .render_disassembly()
            .matches("ArgsSet id=0x0402 argc=1")
            .count(),
        2
    );
    let decompiled = prepared.render_decompiled_trace();
    let runtime = prepared.standalone_runtime_trace_text();
    for (line, index, numeric_index, object) in [
        (216, "nLeftIndex", 0, "cNewLeftDatas"),
        (217, "nRightIndex", 1, "cNewRightDatas"),
    ] {
        let expected = format!("Set aDataBySta({index}) = {object}");
        assert!(decompiled.contains(&expected));
        let store = format!("aDataBySta({numeric_index})[Dictionary] -> {object}");
        assert!(
            runtime
                .lines()
                .any(|row| row.contains(&format!("ExtractData:{line}"))
                    && row.contains("FullEvaluation")
                    && row.contains(&store))
        );
    }
    let output = render_document_emulation_bytes_output(
        hash,
        hash,
        &raw,
        &DocumentEmulationOptions {
            strict: true,
            strict_semantics: true,
            vba_execution_source: VbaExecutionSource::Pcode,
            vba_entrypoints: vec!["DataExtractor::ExtractData".into()],
            ..Default::default()
        },
    )
    .unwrap();
    for (line, index, object) in [(216, 0, "cNewLeftDatas"), (217, 1, "cNewRightDatas")] {
        let store = format!("aDataBySta({index})[Dictionary] -> {object}");
        assert!(output.trace().lines().any(|row| {
            row.contains(&format!("DataExtractor:{line}::ExtractData"))
                && row.contains("FullEvaluation")
                && row.contains(&store)
        }));
    }
    assert!(!output.trace().contains("not decoded"));
    assert!(!output.file_info().contains("not decoded"));
}
