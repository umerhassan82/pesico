{{-- resources/views/upload.blade.php --}}
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
  <title>Upload a File</title>
  {{-- If you already have Tailwind in your build, remove this CDN line --}}
  <script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="min-h-screen bg-gray-50 antialiased">
  <div class="min-h-screen flex items-center justify-center p-6">
    <div class="w-full max-w-md">
      <div class="bg-white rounded-2xl shadow-md border border-gray-100 p-6">
        <h1 class="text-xl font-semibold text-gray-800 mb-1">Upload a file</h1>
        <p class="text-sm text-gray-500 mb-6">Choose a file and hit upload.</p>

        @if (session('status'))
          <div class="mb-4 rounded-lg bg-green-50 text-green-700 text-sm px-4 py-3">
            {{ session('status') }}
          </div>
        @endif

        @if ($errors->any())
          <div class="mb-4 rounded-lg bg-red-50 text-red-700 text-sm px-4 py-3">
            <ul class="list-disc pl-5 space-y-1">
              @foreach ($errors->all() as $error)
                <li>{{ $error }}</li>
              @endforeach
            </ul>
          </div>
        @endif

        <form
          method="POST"
          {{-- action="{{ route('file.upload') }}" --}}
          enctype="multipart/form-data"
          class="space-y-5"
        >
          @csrf

          <div>
            <label for="file" class="block text-sm font-medium text-gray-700 mb-2">
              Select file
            </label>
            <input
              id="file"
              name="file"
              type="file"
              class="block w-full text-sm file:mr-4 file:py-2.5 file:px-4 file:rounded-xl
                     file:border-0 file:bg-gray-900 file:text-white file:cursor-pointer
                     hover:file:bg-black/80 cursor-pointer"
              required
            />
            @error('file')
              <p class="mt-2 text-sm text-red-600">{{ $message }}</p>
            @enderror
          </div>

          <button
            type="submit"
            class="w-full inline-flex items-center justify-center rounded-xl px-4 py-2.5
                   bg-gray-900 text-white text-sm font-medium shadow-sm hover:bg-black/90
                   focus:outline-none focus:ring-2 focus:ring-gray-400 focus:ring-offset-2"
          >
            Upload
          </button>
        </form>
      </div>
    </div>
  </div>
</body>
</html>
