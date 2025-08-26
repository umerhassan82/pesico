<?php

namespace App\Http\Controllers;

use Illuminate\Http\Request;

class UploadController extends Controller
{
    public function store(Request $request)
    {
        $validated = $request->validate([
            'file' => ['required', 'file'],
        ]);

        $path = $request->file('file')->store('uploads', 'public');

        return back()->with('status', 'Uploaded successfully: ' . $path);
    }
}
