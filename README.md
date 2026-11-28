# DeepSeek API Integration for Excel 🐋

Use this Excel module to send chat prompts to the DeepSeek API. You can customize the prompt, model, and other parameters right in your worksheet.

> **Updated November 2026:** DeepSeek retired the model names `deepseek-chat` and `deepseek-reasoner` on July 24, 2026. `mDeepSeek.bas` now uses `deepseek-flash` by default and turns thinking mode off, so the answers stay fast and direct like `deepseek-chat` in the video. To change the model, edit the `DEFAULT_MODEL` constant (or pass a model name to `DS_Chat`). To let the model reason first, like the old `deepseek-reasoner`, set `DEFAULT_THINKING` to `"enabled"` and use a higher `max_tokens` value. Current models: [DeepSeek models & pricing](https://api-docs.deepseek.com/quick_start/pricing). API errors now show DeepSeek's error message in the cell.
>
> If the `mDeepSeek` module in `DeepSeek_Demo.xlsm` still shows `deepseek-chat` in the VBA editor, delete that module and import the updated `mDeepSeek.bas` (VBA editor > File > Import File...).


## Video Tutorial
[![YouTube Video](https://img.youtube.com/vi/ln8oxm9Gvjs/0.jpg)](https://youtu.be/ln8oxm9Gvjs)

## Features
- Send chat prompts to DeepSeek with a simple Excel function.
- Use optional parameters for more control over responses.
- Store your DeepSeek API key in a named range (`DS_API_KEY`) or in the code.

## How It Works
1. Import the `JsonConverter.bas` file into your VBA project.  
2. Import the `mDeepSeek.bas` file into your VBA project.  
3. Add your API key in `mDeepSeek.bas`:
   ```vba
   Private Const API_KEY As String = "YOUR_API_KEY"
   ```
   or create a named range in Excel called `DS_API_KEY` and place your key there.
4. Call the function `DS_Chat` in any cell:
   ```excel
   =DS_Chat("Hello DeepSeek!")
   ```
   This returns the response from the API.

## Optional Parameters
Use these optional parameters to fine-tune your prompt:
```excel
=DS_Chat(
   prompt, 
   [model], 
   [temperature], 
   [max_tokens], 
   [top_p], 
   [frequency_penalty], 
   [presence_penalty]
)
```
- **model:** Choose `"deepseek-flash"` (default) or `"deepseek-v4-pro"`.
- **temperature:** Adjust creativity (0–2).
- **max_tokens:** Set token limit.
- **top_p:** Use nucleus sampling (0–1).
- **frequency_penalty:** Penalize repeated tokens (–2 to 2).
- **presence_penalty:** Encourage new topics (–2 to 2).

## Connect with Me
- **YouTube:** [CodingIsFun](https://youtube.com/c/CodingIsFun)
- **Website:** [PythonAndVBA](https://pythonandvba.com)
- **LinkedIn:** [Sven Bosau](https://www.linkedin.com/in/sven-bosau/)
- **Contact:** [Get in Touch](https://pythonandvba.com/contact)
## 📬 Feedback & Collaboration
If you have ideas, feedback, or want to collaborate, reach out at contact@pythonandvba.com.  
![Logo](https://www.pythonandvba.com/banner-img)
