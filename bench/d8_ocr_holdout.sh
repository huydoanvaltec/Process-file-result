#!/bin/bash
# D8 on the unopened workbook set: OvisOCR3 in HunyuanOCR's place in LocalAI's RAG reading code (as D7), on the pages
# of bench/d8_holdout_pages.txt, each as a one-page PDF (LocalAI renders it to an image itself). Pages are not looked
# at here. Called by bench/run_d8.py holdout (which samples the GPU memory around "read"):
#   bash bench/d8_ocr_holdout.sh serve   start the OvisOCR3 server (vLLM, on LocalAI's network), wait until it answers
#   bash bench/d8_ocr_holdout.sh read    -> out/d8h/in/<file>__p<N>.pdf, out/localai_hy/d8h_ovis/rag/<file>__p<N>/{final.txt,calls.json}
#   bash bench/d8_ocr_holdout.sh stop    remove the server
set -e
cd "$(dirname "$0")/.."
M=$HOME/models
case "$1" in
serve)
  docker rm -f ocr_ovis >/dev/null 2>&1 || true
  docker run -d --name ocr_ovis --network localai_default --gpus all -p 127.0.0.1:8032:8000 -v $M/OvisOCR3:/models/m:ro \
    --ipc=host vllm/vllm-openai:v0.32.0 --model /models/m --served-model-name m --gpu-memory-utilization 0.3 \
    --max-num-seqs 2 --limit-mm-per-prompt '{"image": 2}' --max-model-len 32768 \
    --mm-processor-kwargs '{"images_kwargs": {"min_pixels": 200704, "max_pixels": 8294400}}' >/dev/null
  until curl -sf 127.0.0.1:8032/v1/models | grep -q '"id":"m"'; do
    docker ps -q -f name=ocr_ovis | grep -q . || { echo "ocr_ovis DIED"; docker logs ocr_ovis 2>&1 | tail -5; exit 1; }
    sleep 5
  done
  docker exec ocr_ovis ls /models/m | grep -q . && echo "ocr_ovis ready ($(basename $M/OvisOCR3))"
  ;;
read)
  IN=out/d8h/in
  rm -rf $IN out/localai_hy/d8h_ovis; mkdir -p $IN
  grep -v '^#' bench/d8_holdout_pages.txt | while read stem pages; do
    for p in $pages; do pdfseparate -f $p -l $p "data/holdout_excel/scan/$stem.pdf" "$IN/${stem}__p$p.pdf"; done
  done
  HY_SWAP=ovis HY_SWAP_URL=http://ocr_ovis:8000/v1 HY_SWAP_PROMPT="$(cat $M/OvisOCR3/prompts/document_markdown.txt)" \
    bash out/localai_hy/run_dir.sh d8h_ovis $IN rag
  ;;
stop)
  docker rm -f ocr_ovis >/dev/null 2>&1 || true
  ;;
esac
