# E2FESH | اقفش

<div dir="rtl" align="right">

**الكدب بقي ليه رجلين**

عندك روايتين لنفس الحكاية؟ اكتب الأقوال أو ارفع ملفات القضية، وشوف فين الكلام مش راكب على بعضه.

</div>

E2FESH compares Arabic statements, highlights possible contradictions on a case map, and answers follow-up questions in Egyptian Arabic. A contradiction is a reason to check the evidence. It does not establish that someone lied.

The **Streamlit app** runs on your computer. **Google Colab** runs either Qwen or Nile Chat. Each notebook downloads its base model and loads the matching fine-tuned adapter from Google Drive. You only need to upload each adapter once. No retraining is needed.

[Set up the model](#1-upload-the-adapter-to-google-drive) · [Run the app](#3-run-the-app-on-your-computer) · [Try a case](#5-try-a-case) · [Troubleshooting](#troubleshooting)

## Before you start

- Download or clone the repository. If you downloaded a ZIP, extract it first.
- Have Python available on your computer. The app was checked with Python 3.12 and Streamlit 1.68.
- For live predictions, use a Google account with Drive and access to a Colab GPU, plus an [ngrok account](https://dashboard.ngrok.com/signup).

**Just want to see the interface?** Skip to [step 3](#3-run-the-app-on-your-computer). On **الرئيسية**, choose **جرّب مثال** → **شوف تنبيه اقفش** to preview the animation and sound without Colab. This built-in example does not run the model.

## 1. Upload the adapter to Google Drive

Choose one model to start. Both support chat, evidence comparisons and suggested titles.

| Base model | Adapter ZIP | Colab notebook |
| --- | --- | --- |
| [Qwen3-4B](https://huggingface.co/Qwen/Qwen3-4B) | `Best Adapter Qwen.zip` | [E2FESH_API.ipynb](./E2FESH_API.ipynb) |
| [Nile-Chat-4B](https://huggingface.co/MBZUAI-Paris/Nile-Chat-4B) | `Best Adapter Nile Chat.zip` | [Nile_Chat_API.ipynb](./Nile_Chat_API.ipynb) |

1. Find the matching ZIP in the project folder or check **Releases → Assets** if it was shared separately.
2. Extract it on your computer. Both ZIPs contain a folder called `best_adapter`. Rename that inner folder to **Best Adapter Qwen** or **Best Adapter Nile Chat** before extracting the other ZIP.
3. In [Google Drive](https://drive.google.com/), create `NLP Project Adapter` under **My Drive**. Open it, choose **New → Folder upload** and upload the renamed folder. Wait for the upload to finish.

If you upload both models, your Drive should look like this. Keep all extracted files together. Only the two required files per model are shown.

```text
My Drive/
└── NLP Project Adapter/
    ├── Best Adapter Qwen/
    │   ├── adapter_config.json
    │   └── adapter_model.safetensors
    └── Best Adapter Nile Chat/
        ├── adapter_config.json
        └── adapter_model.safetensors
```

Both notebooks also accept a `best_adapter` subfolder inside the named folder, or `adapter_model.bin` as the weights file. If you used a different Drive location, edit `ADAPTER_ROOT` in cell 1 of the matching notebook.

## 2. Start the model in Colab

1. Open [Google Colab](https://colab.research.google.com/) and upload the notebook from the same row as your ZIP. Run one notebook at a time.
2. Choose **Runtime → Change runtime type**, select a GPU such as **T4**, and save.
3. Click the key icon **Secrets** in the left sidebar. Add both secrets below and turn on **Notebook access** for each.

| Secret name | Value |
| --- | --- |
| `E2FESH_API_KEY` | Create a long, unique password using English letters, numbers and symbols. Keep it for step 4. |
| `NGROK_AUTH_TOKEN` | Copy your [ngrok authtoken](https://dashboard.ngrok.com/get-started/your-authtoken). This stays in Colab. |

4. Select **Runtime → Run all** and allow Drive access. The first run downloads the selected model and may take several minutes.
5. Copy the **HTTPS URL** printed at the end of the output in cell 5. Leave the Colab session running.

## 3. Run the app on your computer

Open a terminal in the folder containing [app.py](./app.py) and [requirements.txt](./requirements.txt). Install the local dependencies on first use.

```sh
python -m pip install --upgrade -r requirements.txt
```

For text-based PDFs, also run `python -m pip install pypdf`. TXT and DOCX work with the standard installation. Scanned images need to be converted to text first.

Start the app and leave the terminal running.

```sh
python -m streamlit run app.py
```

Open the local URL shown in the terminal, usually [http://localhost:8501](http://localhost:8501).

## 4. Connect the app to Colab

1. Click **وصّل كولاب** in the app.
2. Paste the URL from cell 5 into **رابط آخر خلية**. Use the base URL without `/detect` or `/chat`.
3. In **مفتاح اقفش**, enter the **value** you chose for `E2FESH_API_KEY`. Keep the ngrok token in Colab.
4. Click **وصّل وجرّب**. Look for **متصل · Qwen** or **متصل · Nile Chat**.

**Switching models** — Save your chat, stop the current Colab runtime and open the other notebook in a fresh GPU runtime. Enable access to the same two secrets, run all five cells and reconnect using the URL from cell 5 even if it looks unchanged. Choose **قضية جديدة** and send the same evidence to compare the models without reusing saved results.

If you entered statements before connecting, click **كمّل الفحص** to process the pending comparisons. You can keep the existing messages.

## 5. Try a case

Open **التحقيق**. Messages go to regular chat by default, so saying **أهلاً** leaves the case map empty. To submit evidence, select **ببعت دليل** and paste these two lines into one message.

```text
كان الاجتماع يوم الاثنين.
كان الاجتماع يوم الثلاثاء.
```

After sending, check for **2 statements and 1 completed comparison**. If the classifier flags a contradiction, the **اقفش!** alert appears and the map links the statements in red. Review the pair to check whether both statements refer to the same meeting.

- **Ask a follow-up.** After sending evidence, the app returns to chat automatically. Try **فين التناقض بالظبط؟** Generated replies are marked **رد من Qwen** or **رد من Nile Chat**. Only explicitly submitted evidence appears on the map.
- **Compare documents.** Select **ببعت دليل**, attach TXT, DOCX or supported PDF files, then press Send. Everything in that message counts as evidence. Send questions separately. The app checks up to eight pairs per batch. Click **كمّل الفحص** while comparisons remain.
- **Review the map.** Open **خريطة القضية** to read full statements. To correct an older chat, select a statement and choose **شيل من الأدلة**. This removes its comparisons while retaining the original chat. Save to keep the change.
- **Save and resume.** Select **احفظ الشات** before refreshing or closing the page. When connected, the selected model suggests a title on the first save. Edit it or enter your own, then select **احفظ**. Reopen the chat from **السجل** → **افتح الشات**. To request a new title for a saved case, select **اقترح عنوان مع Qwen** or **اقترح عنوان مع Nile Chat** in the save dialog.

## How the model works

| API route | Role |
| --- | --- |
| `GET /health` | Checks server availability. With the app's key, it also verifies access and reports chat support. |
| `POST /detect` | Uses the fine-tuned adapter to classify a pair as `contradiction`, `entailment` or `neutral`. The verdict controls the alert and map. |
| `POST /chat` | Temporarily disables the adapter so the selected base model can explain the results or answer a question in Egyptian Arabic. The adapter is restored afterward. |

To change the assistant's tone, edit `REPLY_STYLE` in cell 3 and rerun that cell. Long cases use selected excerpts and recent conversation history. Check generated explanations against the original statements.

## Troubleshooting

| What you see | What to do |
| --- | --- |
| Cell 1 cannot find the adapter | Check the Drive account, spaces in `NLP Project Adapter`, and the two files in step 1. Remove any extra `best_adapter/best_adapter` nesting from the path. |
| The adapter ZIP is tiny or fails to extract | [GitHub source archives can contain Git LFS pointers](https://docs.github.com/en/repositories/managing-your-repositorys-settings-and-features/managing-repository-settings/managing-git-lfs-objects-in-archives-of-your-repository). Download the full adapter ZIP from the release if available. For a repository using [Git LFS](https://git-lfs.com/), install Git LFS, clone the repository, then run `git lfs pull` inside the clone before extracting the adapter. |
| Colab says the GPU is unavailable | Select a GPU runtime and run all five cells again when a GPU is available. |
| The key is rejected | Check that the app uses the same `E2FESH_API_KEY` value as Colab. If you changed the secret, restart the Colab session and run all cells again. |
| The tunnel is offline or the session ended | Start the notebook again, copy the current URL from cell 5 and reconnect in the app. Your adapter stays in Drive. |
| Two statements but zero comparisons | Connect Colab, then click **كمّل الفحص**. The alert only appears after a contradiction verdict. |
| Classification works but normal chat is unavailable | Check that the connected URL came from `E2FESH_API.ipynb` or `Nile_Chat_API.ipynb`. The older `Model_API.ipynb` only supports classification. |

## Privacy and sharing

The app sends statements, comparison results and recent chat context through ngrok to the Colab URL you enter. Use your own URL and fictional or anonymized cases for demos.

Saved JSON files in `chats/` include messages and extracted document text. Keep them out of version control. Keep credentials in Colab Secrets and clear notebook outputs before publishing. The current app does not use the legacy `e2fesh.db`, which may contain a saved API key. Keep that file private.

